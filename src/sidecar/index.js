import Fastify from 'fastify';
import axios from 'axios';
import CircuitBreaker from 'opossum';
import pRetry from 'p-retry';
import { randomUUID } from 'crypto';
import httpProxy from '@fastify/http-proxy';

function parseCliPorts() {
  const o = {};
  for (const a of process.argv.slice(2)) {
    const m = /^--([^=]+)=(.*)$/.exec(a);
    if (m) o[m[1]] = m[2];
  }
  return o;
}
const cli = parseCliPorts();
const APP_PORT = Number(
  cli['app-port'] ||
    process.env.APP_PORT ||
    process.env.NODE_APP_PORT ||
    3000,
);
const SIDECAR_PORT = Number(
  cli['sidecar-port'] ||
    process.env.SIDECAR_PORT ||
    process.env.PORT ||
    4000,
);
const NODE_ID = process.env.NODE_ID || 'unknown';
const SIDE_CAR_RETRY = Number(process.env.SIDE_CAR_RETRY || 4);

const upstream = `http://127.0.0.1:${APP_PORT}`;

const fastify = Fastify({
  logger: {
    level: process.env.LOG_LEVEL || 'info',
  },
});

const startedAt = Date.now();
const metrics = {
  nodeId: NODE_ID,
  sidecarPort: SIDECAR_PORT,
  upstreamApp: upstream,
  inbound: { total: 0, byStatus: {}, byPath: {} },
  outbound: {
    total: 0,
    success: 0,
    failure: 0,
    retries: 0,
    byTarget: {},
  },
  latency: {
    inbound: { count: 0, totalMs: 0, lastMs: 0 },
    outbound: { count: 0, totalMs: 0, lastMs: 0 },
  },
  breaker: { state: 'closed', opens: 0, halfOpens: 0, closes: 0 },
};

function recordInbound(req, statusCode, latencyMs) {
  metrics.inbound.total += 1;
  metrics.inbound.byStatus[statusCode] =
    (metrics.inbound.byStatus[statusCode] || 0) + 1;
  const pathKey = String(req.url || '').split('?')[0];
  metrics.inbound.byPath[pathKey] = (metrics.inbound.byPath[pathKey] || 0) + 1;
  metrics.latency.inbound.count += 1;
  metrics.latency.inbound.totalMs += latencyMs;
  metrics.latency.inbound.lastMs = latencyMs;
}

function recordOutbound({ targetUrl, success, latencyMs }) {
  metrics.outbound.total += 1;
  if (success) metrics.outbound.success += 1;
  else metrics.outbound.failure += 1;
  const key = (() => {
    try {
      const u = new URL(targetUrl);
      return `${u.host}${u.pathname}`;
    } catch {
      return String(targetUrl);
    }
  })();
  metrics.outbound.byTarget[key] = metrics.outbound.byTarget[key] || {
    success: 0,
    failure: 0,
  };
  if (success) metrics.outbound.byTarget[key].success += 1;
  else metrics.outbound.byTarget[key].failure += 1;
  metrics.latency.outbound.count += 1;
  metrics.latency.outbound.totalMs += latencyMs;
  metrics.latency.outbound.lastMs = latencyMs;
}

async function breakerRequest(config) {
  const resp = await axios({
    validateStatus: () => true,
    timeout: Number(process.env.INVOKE_TIMEOUT_MS || 600_000),
    ...config,
  });
  if (resp.status >= 500 || resp.status === 408) {
    const err = new Error(`upstream ${resp.status}`);
    err.response = resp;
    throw err;
  }
  return resp;
}

const breaker = new CircuitBreaker(breakerRequest, {
  timeout: Number(process.env.BREAKER_TIMEOUT_MS || 60_000),
  errorThresholdPercentage: Number(process.env.BREAKER_ERR_PCT || 50),
  resetTimeout: Number(process.env.BREAKER_RESET_MS || 10_000),
});

breaker.on('open', () => {
  metrics.breaker.state = 'open';
  metrics.breaker.opens += 1;
  fastify.log.warn({ breaker: true, NODE_ID }, 'circuit opened');
});
breaker.on('halfOpen', () => {
  metrics.breaker.state = 'half-open';
  metrics.breaker.halfOpens += 1;
  fastify.log.info({ breaker: true, NODE_ID }, 'circuit half-open');
});
breaker.on('close', () => {
  metrics.breaker.state = 'closed';
  metrics.breaker.closes += 1;
  fastify.log.info({ breaker: true, NODE_ID }, 'circuit closed');
});

async function invokeOutbound({ targetUrl, method = 'GET', body, headers }) {
  const requestId = randomUUID();
  const tsStart = Date.now();
  fastify.log.info(
    {
      direction: 'out',
      NODE_ID,
      requestId,
      targetUrl,
      method,
    },
    'invoke start',
  );
  try {
    const parsedHeaders =
      typeof headers === 'object' && headers !== null ? headers : {};
    const finalHeaders = {
      ...parsedHeaders,
      'x-request-id': requestId,
    };
    let attempt = 0;
    const response = await pRetry(
      () => {
        attempt += 1;
        if (attempt > 1) metrics.outbound.retries += 1;
        return breaker.fire({
          url: targetUrl,
          method,
          data: body,
          headers: finalHeaders,
        });
      },
      {
        retries: SIDE_CAR_RETRY,
        factor: 2,
        minTimeout: 250,
      },
    );
    const latencyMs = Date.now() - tsStart;
    recordOutbound({ targetUrl, success: true, latencyMs });
    fastify.log.info(
      {
        direction: 'out',
        NODE_ID,
        requestId,
        latencyMs,
        status: response.status,
      },
      'invoke done',
    );
    return {
      ok: response.status >= 200 && response.status < 400,
      status: response.status,
      body: response.data,
      requestId,
    };
  } catch (err) {
    const latencyMs = Date.now() - tsStart;
    recordOutbound({ targetUrl, success: false, latencyMs });
    fastify.log.error(
      {
        direction: 'out',
        NODE_ID,
        requestId,
        latencyMs,
        err: String(err?.message ?? err),
        circuitState: breaker.opened
          ? 'open'
          : breaker.halfOpen
            ? 'half-open'
            : 'closed',
      },
      'invoke failed',
    );
    throw err;
  }
}

fastify.addHook('onRequest', async (req) => {
  req.onSidecarIngress = Date.now();
  req.requestId = req.headers['x-request-id'] || randomUUID();
});

fastify.addHook('onResponse', async (req, reply) => {
  if (String(req.url).startsWith('/sidecar/invoke')) return;
  const latencyMs = Date.now() - (req.onSidecarIngress ?? Date.now());
  recordInbound(req, reply.statusCode, latencyMs);
  fastify.log.info(
    {
      direction: 'in',
      NODE_ID,
      requestId: req.requestId,
      method: req.method,
      url: req.url,
      status: reply.statusCode,
      latencyMs,
    },
    'ingress',
  );
});

fastify.post('/sidecar/invoke', async (req, reply) => {
  const { targetUrl, method, body, headers } = req.body || {};
  if (!targetUrl) {
    reply.code(400);
    return { error: 'targetUrl required' };
  }
  try {
    const result = await invokeOutbound({ targetUrl, method, body, headers });
    return { result };
  } catch (e) {
    reply.code(503);
    return {
      error: 'invoke_failed',
      detail: String(e?.message ?? e),
    };
  }
});

fastify.get('/sidecar/metrics', async () => {
  const inboundAvg = metrics.latency.inbound.count
    ? metrics.latency.inbound.totalMs / metrics.latency.inbound.count
    : 0;
  const outboundAvg = metrics.latency.outbound.count
    ? metrics.latency.outbound.totalMs / metrics.latency.outbound.count
    : 0;
  return {
    nodeId: NODE_ID,
    sidecarPort: SIDECAR_PORT,
    upstreamApp: upstream,
    uptimeMs: Date.now() - startedAt,
    inbound: metrics.inbound,
    outbound: metrics.outbound,
    breaker: metrics.breaker,
    latency: {
      inboundAvgMs: Number(inboundAvg.toFixed(2)),
      outboundAvgMs: Number(outboundAvg.toFixed(2)),
      lastInboundMs: metrics.latency.inbound.lastMs,
      lastOutboundMs: metrics.latency.outbound.lastMs,
    },
  };
});

fastify.get('/sidecar/health', async () => ({
  ok: true,
  nodeId: NODE_ID,
  upstreamApp: upstream,
  breakerState: metrics.breaker.state,
}));

await fastify.register(httpProxy, {
  upstream,
  prefix: '/proxy',
  rewritePrefix: '',
});

await fastify.listen({
  host: process.env.LISTEN_HOST || '0.0.0.0',
  port: SIDECAR_PORT,
});
fastify.log.info({ NODE_ID, upstreamProxyTo: upstream }, 'sidecar listening');

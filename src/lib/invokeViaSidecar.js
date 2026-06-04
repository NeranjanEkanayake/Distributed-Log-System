import axios from 'axios';

/** Build URL for invoking another node's sidecar /proxy/<path>. */
export function peerProxyUrl(publicBaseUrl, path) {
  const base = String(publicBaseUrl).replace(/\/$/, '');
  const p = path.startsWith('/') ? path.slice(1) : path;
  return `${base}/proxy/${p}`;
}

/**
 * App calls localhost sidecar to reach cluster peers or coordinator.
 */
export async function invokeViaLocalSidecar({
  localSidecarUrl,
  targetUrl,
  method = 'GET',
  body,
  headers = {},
}) {
  const invokeUrl =
    `${String(localSidecarUrl).replace(/\/$/, '')}/sidecar/invoke`;
  const { data } = await axios.post(
    invokeUrl,
    { targetUrl, method, body: body ?? null, headers },
    { timeout: 300_000 },
  );
  return data.result;
}

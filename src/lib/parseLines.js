import { mkdir, writeFile } from 'fs/promises';
import path from 'path';
import readline from 'readline';
import { createReadStream } from 'fs';
import { normalizeSeverityToken } from './severities.js';

const SEVERITY_RE =
  /\b(INFO|DEBUG|WARNING|WARN|ERROR|CRITICAL)\b\s*(?!count)/i;

const CRITICAL_RE =
  /\b(fatal|critical|crash|panic|out of memory|oom|deadlock|anr|kernel panic|sigsegv|stack overflow)\b/i;

const ERROR_RE =
  /(\bexception\b|\berror\b|err_|\bfail(ed|ure)?\b|\babort(ed)?\b|\bdenied\b|\brefused\b|\breject(ed)?\b|\bunauthorized\b|\bnot found\b|\bnullpointer\b)/i;

const WARNING_RE =
  /\b(warn|warning|timeout|retry|retries|deprecated|slow|throttl|missing|invalid|unsupported|stale|degrad|notify|alert|skip(ped)?)\b/i;

const DEBUG_RE =
  /\b(debug|trace|onCreate|onStart|onResume|onPause|onStop|onDestroy|onReceive|onResult|onExtend|onStandStepChanged|calculate[A-Z][A-Za-z]*|process[A-Z][A-Za-z]*|flush|get[A-Z][A-Za-z]*|set[A-Z][A-Za-z]*|insert[A-Z][A-Za-z]*|save[A-Z][A-Za-z]*|update[A-Z][A-Za-z]*|listener|broadcast|sensor|verbose)\b/;

export const UNIQUE_CAP_PER_SEVERITY = Number(
  process.env.UNIQUE_CAP_PER_SEVERITY || 500,
);
export const SAMPLE_MSG_MAX_LEN = Number(process.env.SAMPLE_MSG_MAX_LEN || 200);

const INFER_SEVERITY = process.env.INFER_SEVERITY !== '0';

export function emptyCountsPayload() {
  return {
    counts: {},
    uniqueSamples: {},
  };
}

export function inferSeverity(line) {
  const s = String(line);
  if (!s.trim()) return null;
  if (CRITICAL_RE.test(s)) return 'CRITICAL';
  if (ERROR_RE.test(s)) return 'ERROR';
  if (WARNING_RE.test(s)) return 'WARNING';
  if (DEBUG_RE.test(s)) return 'DEBUG';
  return 'INFO';
}

export function classifyLine(line) {
  const m = String(line).match(SEVERITY_RE);
  if (m) return normalizeSeverityToken(m[1]);
  if (INFER_SEVERITY) return inferSeverity(line);
  return null;
}

export function parseLineInto(payload, line) {
  const sev = classifyLine(line);
  if (!sev) return;
  payload.counts[sev] = (payload.counts[sev] || 0) + 1;
  let samples = payload.uniqueSamples[sev];
  if (!samples) samples = [];
  if (samples.length < UNIQUE_CAP_PER_SEVERITY) {
    const msg = String(line).trim().slice(0, SAMPLE_MSG_MAX_LEN);
    if (!samples.includes(msg)) samples.push(msg);
  }
  payload.uniqueSamples[sev] = samples;
}

export function analyzeTextBlock(text) {
  const payload = emptyCountsPayload();
  for (const line of text.split(/\r?\n/)) {
    if (line.trim() === '') continue;
    parseLineInto(payload, line);
  }
  return payload;
}

export async function analyzeFileArtifact(absolutePath) {
  const rl = readline.createInterface({
    input: createReadStream(absolutePath),
    crlfDelay: Infinity,
  });
  const payload = emptyCountsPayload();
  for await (const line of rl) {
    parseLineInto(payload, line);
  }
  return payload;
}

export async function sliceLinesToFile(srcPath, startLine, endInclusive, destPath) {
  await mkdir(path.dirname(destPath), { recursive: true });
  const rl = readline.createInterface({
    input: createReadStream(srcPath),
    crlfDelay: Infinity,
  });
  let idx = 0;
  const lines = [];
  for await (const line of rl) {
    idx += 1;
    if (idx < startLine) continue;
    if (idx > endInclusive) break;
    lines.push(line);
  }
  await writeFile(destPath, lines.join('\n'), 'utf8');
}

export async function countLinesInFile(filePath) {
  let n = 0;
  const rl = readline.createInterface({
    input: createReadStream(filePath),
    crlfDelay: Infinity,
  });
  for await (const _line of rl) {
    n += 1;
  }
  return n;
}

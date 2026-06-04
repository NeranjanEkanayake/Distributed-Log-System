import { parentPort, workerData } from 'worker_threads';
import { analyzeFileArtifact } from './parseLines.js';

const { artifactPath } = workerData;
analyzeFileArtifact(artifactPath)
  .then((r) => {
    parentPort.postMessage(r);
  })
  .catch((e) => {
    parentPort.postMessage({ error: String(e?.message ?? e) });
  });

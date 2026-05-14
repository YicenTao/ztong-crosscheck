const fs = require('fs');
const { parentPort, workerData } = require('worker_threads');
const { reconcile, getLogFilePath } = require('./reconcile');

function sendProgress(progress) {
  parentPort.postMessage({ type: 'progress', progress });
}

(async () => {
  try {
    const result = await reconcile(workerData, sendProgress);
    parentPort.postMessage({ type: 'done', result });
  } catch (error) {
    try {
      const outputFile = workerData && workerData.outputFile;
      const logFile = getLogFilePath(outputFile);
      if (logFile) {
        fs.appendFileSync(logFile, `\n[${new Date().toLocaleString()}] ERROR: ${error && error.stack ? error.stack : String(error)}\n`, 'utf8');
      }
    } catch (_logError) {}

    parentPort.postMessage({
      type: 'error',
      message: error && error.message ? error.message : String(error),
      stack: error && error.stack ? error.stack : ''
    });
  }
})();

const fs = require('fs');
const { reconcile, getLogFilePath } = require('./reconcile');

function sendProgress(progress) {
  if (process && typeof process.send === 'function') {
    process.send({ type: 'progress', progress });
  }
}

async function run(payload) {
  try {
    try {
      const v8 = require('v8');
      const heapLimitMb = Math.round(v8.getHeapStatistics().heap_size_limit / 1024 / 1024);
      console.log(`[reconcile child] effective heap limit: ${heapLimitMb} MB`);
    } catch (_error) {}

    const result = await reconcile(payload, sendProgress);
    if (process && typeof process.send === 'function') {
      process.send({ type: 'done', result });
    }
  } catch (error) {
    try {
      const outputFile = payload && payload.outputFile;
      const logFile = getLogFilePath(outputFile);
      if (logFile) {
        fs.appendFileSync(
          logFile,
          `\n[${new Date().toLocaleString()}] ERROR: ${error && error.stack ? error.stack : String(error)}\n`,
          'utf8'
        );
      }
    } catch (_logError) {}

    if (process && typeof process.send === 'function') {
      process.send({
        type: 'error',
        message: error && error.message ? error.message : String(error),
        stack: error && error.stack ? error.stack : ''
      });
    } else {
      console.error(error && error.stack ? error.stack : error);
      process.exitCode = 1;
    }
  }
}

process.on('message', (message) => {
  if (!message || message.type !== 'run') return;
  run(message.payload || {});
});

process.on('uncaughtException', (error) => {
  if (process && typeof process.send === 'function') {
    process.send({
      type: 'error',
      message: error && error.message ? error.message : String(error),
      stack: error && error.stack ? error.stack : ''
    });
  }
  process.exit(1);
});

process.on('unhandledRejection', (reason) => {
  const error = reason instanceof Error ? reason : new Error(String(reason));
  if (process && typeof process.send === 'function') {
    process.send({
      type: 'error',
      message: error.message,
      stack: error.stack || ''
    });
  }
  process.exit(1);
});

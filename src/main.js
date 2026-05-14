const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const path = require('path');
const { fork, spawnSync } = require('child_process');
const { loadRulesFromExcel } = require('./ruleLoader');

// Helps the browser process, but the heavy reconciliation now runs in a separate
// Node child process with its own explicit --max-old-space-size flag.
app.commandLine.appendSwitch('js-flags', '--max-old-space-size=4096');

function createWindow() {
  const mainWindow = new BrowserWindow({
    width: 980,
    height: 720,
    minWidth: 860,
    minHeight: 620,
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false
    }
  });

  mainWindow.loadFile(path.join(__dirname, 'index.html'));
}

app.whenReady().then(() => {
  createWindow();

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

ipcMain.handle('dialog:openExcel', async (_event, options = {}) => {
  const result = await dialog.showOpenDialog({
    title: options.title || '选择 Excel 文件',
    properties: options.multiSelections ? ['openFile', 'multiSelections'] : ['openFile'],
    filters: [
      { name: 'Excel Files', extensions: ['xlsx', 'xlsm', 'xls'] },
      { name: 'All Files', extensions: ['*'] }
    ]
  });
  if (result.canceled) return [];
  return result.filePaths;
});

ipcMain.handle('dialog:saveExcel', async () => {
  const result = await dialog.showSaveDialog({
    title: '保存对账结果',
    defaultPath: '4月中通对账单.xlsx',
    filters: [{ name: 'Excel Workbook', extensions: ['xlsx'] }]
  });
  if (result.canceled) return '';
  return result.filePath;
});

function getChildHeapMb() {
  const fromEnv = Number(process.env.ZTO_RECONCILE_HEAP_MB || process.env.ZTO_HEAP_MB);
  if (Number.isFinite(fromEnv) && fromEnv >= 4096) return Math.floor(fromEnv);
  return 12288;
}

function findNodeExecutable() {
  const candidates = [
    process.env.ZTO_NODE_PATH,
    process.env.npm_node_execpath,
    process.env.NODE_EXE,
    process.env.NODE
  ].filter(Boolean);

  for (const candidate of candidates) {
    try {
      if (candidate && require('fs').existsSync(candidate)) return candidate;
    } catch (_error) {}
  }

  try {
    const command = process.platform === 'win32' ? 'where' : 'which';
    const result = spawnSync(command, ['node'], { encoding: 'utf8' });
    const first = String(result.stdout || '').split(/\r?\n/).map((item) => item.trim()).find(Boolean);
    if (first) return first;
  } catch (_error) {}

  return process.execPath;
}

function runReconciliationInChildProcess(payload, sender) {
  return new Promise((resolve, reject) => {
    const childScript = path.join(__dirname, 'reconcileChild.js');
    const heapMb = getChildHeapMb();

    const nodeExecPath = findNodeExecutable();
    const isElectronExec = path.basename(nodeExecPath).toLowerCase().includes('electron');

    const child = fork(childScript, [], {
      // Important: use the real node.exe from npm/PATH when available.
      // Forking with Electron's own exe can silently ignore max-old-space-size
      // and crash near 4GB even when a larger limit is requested.
      execPath: nodeExecPath,
      execArgv: [`--max-old-space-size=${heapMb}`],
      env: {
        ...process.env,
        ZTO_RECONCILE_HEAP_MB: String(heapMb),
        // Only needed if we must fall back to Electron as the executable.
        ...(isElectronExec ? { ELECTRON_RUN_AS_NODE: '1' } : {})
      },
      stdio: ['ignore', 'pipe', 'pipe', 'ipc']
    });

    console.log(`[reconcile child] nodeExecPath=${nodeExecPath}; heapMb=${heapMb}`);

    let settled = false;
    let stderrBuffer = '';

    child.stdout.on('data', (chunk) => {
      const text = String(chunk || '').trim();
      if (text) console.log(`[reconcile child] ${text}`);
    });

    child.stderr.on('data', (chunk) => {
      const text = String(chunk || '');
      stderrBuffer += text;
      if (stderrBuffer.length > 12000) stderrBuffer = stderrBuffer.slice(-12000);
      if (text.trim()) console.error(`[reconcile child] ${text.trim()}`);
    });

    child.on('message', (message) => {
      if (!message || !message.type) return;

      if (message.type === 'progress') {
        sender.send('reconcile:progress', message.progress);
        return;
      }

      if (message.type === 'done') {
        settled = true;
        resolve(message.result);
        child.disconnect();
        child.kill();
        return;
      }

      if (message.type === 'error') {
        settled = true;
        const error = new Error(message.message || 'Reconciliation failed.');
        error.stack = message.stack || error.stack;
        reject(error);
        child.disconnect();
        child.kill();
      }
    });

    child.on('error', (error) => {
      if (!settled) {
        settled = true;
        reject(error);
      }
    });

    child.on('exit', (code, signal) => {
      if (settled) return;
      settled = true;
      const details = stderrBuffer ? `\n\nChild process log:\n${stderrBuffer}` : '';
      reject(new Error(`Reconciliation child process stopped unexpectedly. code=${code}, signal=${signal}.${details}`));
    });

    child.send({ type: 'run', payload });
  });
}

ipcMain.handle('rules:loadExcel', async (_event, ruleFile) => {
  if (!ruleFile) {
    throw new Error('请选择运费规则表。');
  }

  return loadRulesFromExcel(ruleFile);
});

ipcMain.handle('reconcile:run', async (event, payload) => {
  return runReconciliationInChildProcess(payload, event.sender);
});

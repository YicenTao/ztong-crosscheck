Fix for ERR_WORKER_INVALID_EXEC_ARGV: --expose-gc

Replace files into your src folder. If you already applied zto_memory_oom_fix_v2_patch.zip, you can replace only src/main.js from this zip.

Then run:
node --check .\src\main.js
npm start

This version removes the Electron-incompatible worker execArgv flag while keeping the larger worker memory limit.

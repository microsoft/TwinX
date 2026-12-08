import { spawn } from 'node:child_process';

// Keep a separate Windows console lifetime without launching PowerShell in detached mode.
// This host waits for the coordinator to finish preparation and atomic publication.
const child = spawn('pwsh', [...process.argv.slice(2), '-ProgressPid', String(process.pid)], {
  stdio: 'inherit', windowsHide: true,
});
child.once('error', error => {
  console.error(`Automatic PowerShell installer failed to start: ${error.message}`);
  process.exitCode = 1;
});
child.once('exit', (code, signal) => {
  if (signal) console.error(`Automatic PowerShell installer terminated: ${signal}`);
  process.exitCode = code ?? 1;
});

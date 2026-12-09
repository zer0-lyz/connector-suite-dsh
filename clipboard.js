// 剪贴板读写。直接调用系统命令，不落盘、不进日志。
// 只在 macOS 上有 pbpaste/pbcopy；其他系统返回"不支持"，不报错崩溃。
import { execFile, spawn } from 'node:child_process';
import { promisify } from 'node:util';

const execFileAsync = promisify(execFile);

const CLIPBOARD_ENV = { LANG: 'en_US.UTF-8', LC_ALL: 'en_US.UTF-8' };
const available = process.platform === 'darwin';

export async function readSystemClipboard() {
  if (!available) throw { code: 'CLIPBOARD_UNSUPPORTED', message: '当前系统不支持剪贴板读写。' };
  const { stdout } = await execFileAsync('/usr/bin/pbpaste', [], {
    timeout: 3000, maxBuffer: 1024 * 1024 * 8, encoding: 'utf8', env: { ...process.env, ...CLIPBOARD_ENV },
  });
  return String(stdout || '');
}

export function writeSystemClipboard(text) {
  if (!available) throw { code: 'CLIPBOARD_UNSUPPORTED', message: '当前系统不支持剪贴板读写。' };
  return new Promise((resolve, reject) => {
    const child = spawn('/usr/bin/pbcopy', [], { stdio: ['pipe', 'ignore', 'pipe'], env: { ...process.env, ...CLIPBOARD_ENV } });
    let stderr = '';
    child.stderr.on('data', (chunk) => { stderr += chunk; });
    child.on('error', reject);
    child.on('close', (code) => (code === 0 ? resolve() : reject(new Error(stderr.trim() || `pbcopy exited with code ${code}`))));
    child.stdin.end(String(text || ''));
  });
}

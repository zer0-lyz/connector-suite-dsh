// 回归：Windows PowerShell 5.1 用 -File 跑脚本时按 ANSI(GBK) 解码，
// 脚本里只要有非 ASCII 字符（中文注释/中文报错文案）且没有 UTF-8 BOM，
// 就会把多字节序列解成乱码，其中碰巧出现的引号会让整份脚本解析失败。
// 表现是 setup 报"无法调用 Windows 证书脚本：…意外的标记 '}'"，而不是任何业务错误。
// 编辑工具重写文件时可能把 BOM 抹掉，所以这里钉死：必须有 BOM，且 PowerShell 自己能解析通过。
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const IS_WINDOWS = process.platform === 'win32';
const SCRIPT = fileURLToPath(new URL('../scripts/windows/connector-suite-cert.ps1', import.meta.url));

test('证书脚本带 UTF-8 BOM', { skip: !IS_WINDOWS }, async () => {
  const bytes = await readFile(SCRIPT);
  assert.deepEqual([...bytes.subarray(0, 3)], [0xef, 0xbb, 0xbf], `${SCRIPT} 必须以 UTF-8 BOM 开头，否则 Windows PowerShell 会按 GBK 解码`);
});

test('证书脚本能被 Windows PowerShell 解析', { skip: !IS_WINDOWS }, () => {
  const script = `$ErrorActionPreference='Stop'
$errors = $null
$null = [System.Management.Automation.Language.Parser]::ParseFile('${SCRIPT.replace(/'/g, "''")}', [ref]$null, [ref]$errors)
[Console]::Out.Write((@($errors).Count))`;
  const count = execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand',
    Buffer.from(script, 'utf16le').toString('base64')], { encoding: 'utf8', windowsHide: true, timeout: 60000 }).trim();
  assert.equal(count, '0', `证书脚本解析失败，共 ${count} 处语法错误`);
});

// 剪贴板读写。直接调用系统命令，不落盘、不进日志。
// macOS 用 pbpaste/pbcopy；Windows 用 powershell.exe 的 Get-Clipboard/Set-Clipboard；
// 其他系统返回"不支持"，不报错崩溃。
import { execFile, spawn } from 'node:child_process';
import { promisify } from 'node:util';

const execFileAsync = promisify(execFile);

const CLIPBOARD_ENV = { LANG: 'en_US.UTF-8', LC_ALL: 'en_US.UTF-8' };
const available = process.platform === 'darwin';
const isWindows = process.platform === 'win32';

const WINDOWS_TIMEOUT_MS = 10000;
const WINDOWS_MAX_BUFFER = 1024 * 1024 * 32;
// 脚本自己在 stdout 上输出的失败标记（UTF-8），用来绕开 PowerShell 错误流的本地代码页。
const WINDOWS_ERROR_MARKER = 'CLIPBOARD_ERROR:';

// 两条脚本都用 -EncodedCommand（UTF-16LE base64）下发，避开命令行引号/长度问题。
// 两边都先把 stdout 换成不带 BOM 的 UTF-8 StreamWriter 再写，
// 这样 PowerShell 既不会按本地代码页编码，也不会在末尾补换行。
const WINDOWS_PREAMBLE = [
  "$ErrorActionPreference = 'Stop'",
  "$ProgressPreference = 'SilentlyContinue'",
];

const WINDOWS_READ_SCRIPT = [
  ...WINDOWS_PREAMBLE,
  '$out = New-Object System.IO.StreamWriter([Console]::OpenStandardOutput(), (New-Object System.Text.UTF8Encoding($false)))',
  '$text = $null',
  '$last = $null',
  // 剪贴板被别的进程占用时 Get-Clipboard 抛 ExternalException。
  // 真机上 WPS 占用剪贴板时，8 次 × 60ms（约 0.5 秒）不够，会把整条写入打成 CLIPBOARD_FAILED；
  // 改成 10 次递增退避（60→300ms，合计约 2.4 秒），仍远小于 10 秒超时。
  'for ($i = 0; $i -lt 10; $i++) {',
  '  try { $text = Get-Clipboard -Raw; $last = $null; break }',
  '  catch { $last = $_; Start-Sleep -Milliseconds ([Math]::Min(60 * ($i + 1), 300)) }',
  '}',
  'if ($null -ne $last) {',
  `  $out.Write('${WINDOWS_ERROR_MARKER}' + $last.Exception.GetType().Name + ': ' + $last.Exception.Message)`,
  '  $out.Flush(); exit 1',
  '}',
  // Get-Clipboard -Raw 在没有文本时返回 $null，按空串处理。
  'if ($null -ne $text) { $out.Write([string]$text) }',
  '$out.Flush()',
].join('\n');

// 写：必须读原始字节再按 UTF-8 解码。[Console]::In.ReadToEnd() 走的是
// [Console]::InputEncoding（本机是 gb2312），中文会直接乱码。
// 空串要走 Set-Clipboard -Value $null（清空剪贴板）；-Value '' 会抛 ArgumentNullException。
const WINDOWS_WRITE_SCRIPT = [
  ...WINDOWS_PREAMBLE,
  '$stream = [Console]::OpenStandardInput()',
  '$buffer = New-Object System.IO.MemoryStream',
  '$stream.CopyTo($buffer)',
  '$text = [Text.Encoding]::UTF8.GetString($buffer.ToArray())',
  '$last = $null',
  // 剪贴板被别的进程占用时 Set-Clipboard 抛 ExternalException，重试策略与读侧一致。
  'for ($i = 0; $i -lt 10; $i++) {',
  '  try {',
  '    if ($text.Length -eq 0) { Set-Clipboard -Value $null } else { Set-Clipboard -Value $text }',
  '    $last = $null; break',
  '  } catch { $last = $_; Start-Sleep -Milliseconds ([Math]::Min(60 * ($i + 1), 300)) }',
  '}',
  'if ($null -ne $last) {',
  '  $out = New-Object System.IO.StreamWriter([Console]::OpenStandardOutput(), (New-Object System.Text.UTF8Encoding($false)))',
  `  $out.Write('${WINDOWS_ERROR_MARKER}' + $last.Exception.GetType().Name + ': ' + $last.Exception.Message)`,
  '  $out.Flush(); exit 1',
  '}',
].join('\n');

function windowsPowershellArgs(script) {
  return [
    '-NoProfile',
    '-NonInteractive',
    // -STA 必须加：不加的话 Set-Clipboard 抛 "Requested Clipboard operation did not succeed."。
    '-STA',
    '-EncodedCommand',
    Buffer.from(script, 'utf16le').toString('base64'),
  ];
}

function clipboardFailure(message, cause) {
  const error = new Error(message);
  error.code = 'CLIPBOARD_FAILED';
  if (cause !== undefined) error.cause = cause;
  return error;
}

function toText(value) {
  return Buffer.isBuffer(value) ? value.toString('utf8') : String(value ?? '');
}

/** 优先用脚本自己写的 UTF-8 失败行；否则退回去 CLIXML 错误流里的 Error 记录。 */
function windowsErrorDetail(stdout, stderr) {
  const out = toText(stdout);
  const marked = out.indexOf(WINDOWS_ERROR_MARKER);
  if (marked >= 0) return out.slice(marked + WINDOWS_ERROR_MARKER.length).trim().slice(0, 300);
  const raw = toText(stderr);
  const errors = [...raw.matchAll(/<S S="Error">([\s\S]*?)<\/S>/g)]
    .map((match) => match[1].replace(/_x000D__x000A_/g, ' ').replace(/_x[0-9A-Fa-f]{4}_/g, '').trim())
    .filter(Boolean);
  if (errors.length) return errors.join(' ').slice(0, 300);
  return raw.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 300);
}

function describeWindowsFailure(error, stdout, stderr, label) {
  if (error?.code === 'ENOENT') return clipboardFailure(`找不到 powershell.exe，无法${label}系统剪贴板。`, error);
  if (error?.killed || error?.signal) return clipboardFailure(`${label}系统剪贴板超时（${WINDOWS_TIMEOUT_MS}ms）。`, error);
  const detail = windowsErrorDetail(stdout, stderr) || error?.message || `退出码 ${error?.code}`;
  return clipboardFailure(`${label}系统剪贴板失败：${detail}`, error);
}

async function readWindowsClipboard() {
  let stdout;
  try {
    ({ stdout } = await execFileAsync('powershell.exe', windowsPowershellArgs(WINDOWS_READ_SCRIPT), {
      timeout: WINDOWS_TIMEOUT_MS, maxBuffer: WINDOWS_MAX_BUFFER, encoding: 'buffer', windowsHide: true,
    }));
  } catch (error) {
    throw describeWindowsFailure(error, error?.stdout, error?.stderr, '读取');
  }
  return toText(stdout);
}

function writeWindowsClipboard(text) {
  return new Promise((resolve, reject) => {
    let child;
    try {
      child = spawn('powershell.exe', windowsPowershellArgs(WINDOWS_WRITE_SCRIPT), {
        stdio: ['pipe', 'pipe', 'pipe'], windowsHide: true,
      });
    } catch (error) {
      reject(describeWindowsFailure(error, '', '', '写入'));
      return;
    }
    let stdout = '';
    let stderr = '';
    let settled = false;
    const finish = (fn, value) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      fn(value);
    };
    const timer = setTimeout(() => {
      try { child.kill(); } catch { /* 进程可能已经退出 */ }
      finish(reject, clipboardFailure(`写入系统剪贴板超时（${WINDOWS_TIMEOUT_MS}ms）。`));
    }, WINDOWS_TIMEOUT_MS);
    child.stdout.on('data', (chunk) => { stdout += chunk; });
    child.stderr.on('data', (chunk) => { stderr += chunk; });
    child.on('error', (error) => finish(reject, describeWindowsFailure(error, stdout, stderr, '写入')));
    child.on('close', (code) => finish(
      code === 0 ? resolve : reject,
      code === 0
        ? undefined
        : clipboardFailure(`写入系统剪贴板失败：${windowsErrorDetail(stdout, stderr) || `退出码 ${code}`}`),
    ));
    child.stdin.on('error', () => { /* 交给 close/error 收口 */ });
    child.stdin.end(Buffer.from(String(text ?? ''), 'utf8'));
  });
}

export async function readSystemClipboard() {
  if (available) {
    const { stdout } = await execFileAsync('/usr/bin/pbpaste', [], {
      timeout: 3000, maxBuffer: 1024 * 1024 * 8, encoding: 'utf8', env: { ...process.env, ...CLIPBOARD_ENV },
    });
    return String(stdout || '');
  }
  if (isWindows) return readWindowsClipboard();
  throw { code: 'CLIPBOARD_UNSUPPORTED', message: '当前系统不支持剪贴板读写。' };
}

export function writeSystemClipboard(text) {
  if (available) {
    return new Promise((resolve, reject) => {
      const child = spawn('/usr/bin/pbcopy', [], { stdio: ['pipe', 'ignore', 'pipe'], env: { ...process.env, ...CLIPBOARD_ENV } });
      let stderr = '';
      child.stderr.on('data', (chunk) => { stderr += chunk; });
      child.on('error', reject);
      child.on('close', (code) => (code === 0 ? resolve() : reject(new Error(stderr.trim() || `pbcopy exited with code ${code}`))));
      child.stdin.end(String(text || ''));
    });
  }
  if (isWindows) return writeWindowsClipboard(text);
  throw { code: 'CLIPBOARD_UNSUPPORTED', message: '当前系统不支持剪贴板读写。' };
}

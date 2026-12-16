// 一键配置：把原来安装器里的三步（证书、Office 加载项清单、WPS 加载项注册）搬进插件。
// 设计原则：
//   1. 幂等。重复执行不产生副作用，已是目标状态就报告"无需改动"。
//   2. 校验目标并备份需要覆盖的内容；跨步骤或跨进程失败可能留下部分结果，必须如实报告。
//   3. 只写本机用户目录并尝试登录钥匙串信任；如需额外授权则提示用户。
//   4. Office 目标固定绑定本插件的本机 HTTPS 地址，WPS 目标须由调用入口验证。
import { execFile, spawn } from 'node:child_process';
import { promisify } from 'node:util';
import { createHash } from 'node:crypto';
import { homedir } from 'node:os';
import { join, basename, dirname, resolve, isAbsolute, relative, sep } from 'node:path';
import { existsSync, realpathSync } from 'node:fs';
import { mkdir, readFile, writeFile, copyFile, readdir, rename, mkdtemp, unlink, chmod, rm, lstat } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { isWellFormedXml } from './xmlValidate.js';

const run = promisify(execFile);

const IS_WINDOWS = process.platform === 'win32';
const IS_DARWIN = process.platform === 'darwin';
// 证书脚本随插件分发；Windows 上由 PowerShell 生成并信任证书。
const WINDOWS_CERT_SCRIPT = fileURLToPath(new URL('./scripts/windows/connector-suite-cert.ps1', import.meta.url));

// 插件自己提供加载项页面和接口，所以这两个默认地址必须是插件自己的固定端口，
// 不能是原版后台的（40116 / 3891）。WPS 加载项是普通 http 页面，不需要 https。
const DEFAULT_OFFICE_BASE_URL = 'https://localhost:40261';
const DEFAULT_WPS_ADDIN_URL = 'http://127.0.0.1:40260';

// 清单里可能残留的历史服务地址。随插件分发的那份清单已经是插件端口，
// 但用户机器上旧版本写进去的清单、以及测试用的样例清单仍是原版地址，
// 所以写入前对每个已知地址都改一遍，而不是只认一个。
const LEGACY_OFFICE_BASE_URLS = [
  'https://localhost:40116',
  'http://127.0.0.1:40115',
];

/**
 * 解析目标路径本身，不做安全校验。resolvePaths 在它之上加"必须是本插件专属目录"的判断。
 * 主目录可以覆盖（测试时指向临时目录），这样真实写入逻辑也能离线验证。
 *
 * Windows 上 %LOCALAPPDATA% / %APPDATA% 只在没有显式传 home 时才读环境变量；
 * 显式传 home（测试、隔离验证）时一律落在 home\AppData\… 下，绝不碰真实用户目录。
 */
export function pathLayout(home) {
  const explicitHome = home !== undefined;
  home ||= homedir();
  const override = !explicitHome && process.env.CONNECTOR_SUITE_DSH_CERT_DIR;
  if (override && !isAbsolute(override)) throw new Error('CONNECTOR_SUITE_DSH_CERT_DIR 必须为绝对路径');
  if (IS_WINDOWS) {
    const local = explicitHome ? join(home, 'AppData', 'Local') : (process.env.LOCALAPPDATA || join(home, 'AppData', 'Local'));
    const roaming = explicitHome ? join(home, 'AppData', 'Roaming') : (process.env.APPDATA || join(home, 'AppData', 'Roaming'));
    const dedicatedRoot = join(local, 'connector-suite-dsh');
    const backupBase = join(local, 'Connector Suite', 'backups');
    return {
      home,
      dedicatedRoot,
      legacyRoot: join(local, 'Office Connector'),
      certDir: override ? resolve(override) : join(dedicatedRoot, 'certs'),
      certSettingsPath: join(dedicatedRoot, 'config', 'certificate-settings.json'),
      certBackupRoot: join(backupBase, 'office-certs'),
      // Windows 上清单落本插件专属目录，再由注册表指向它；不写 macOS 的 wef 目录。
      officeWef: [join(dedicatedRoot, 'addin')],
      officeRegistryKey: resolveOfficeRegistryKey(explicitHome ? home : undefined),
      wpsJsaddons: join(roaming, 'kingsoft', 'wps', 'jsaddons'),
      wpsBackupRoot: join(backupBase, 'wps-jsaddons'),
    };
  }
  const dedicatedRoot = join(home, '.local/share/connector-suite-dsh');
  return {
    home,
    dedicatedRoot,
    legacyRoot: resolve(home, '.local/share/office-connector'),
    certDir: override ? resolve(override) : join(dedicatedRoot, 'certs'),
    certSettingsPath: join(dedicatedRoot, 'config', 'certificate-settings.json'),
    certBackupRoot: join(home, 'Library/Application Support/Connector Suite/backups/office-certs'),
    officeWef: [
      join(home, 'Library/Containers/com.microsoft.Excel/Data/Documents/wef'),
      join(home, 'Library/Containers/com.microsoft.Word/Data/Documents/wef'),
    ],
    officeRegistryKey: null,
    wpsJsaddons: join(home, 'Library/Containers/com.kingsoft.wpsoffice.mac/Data/.kingsoft/wps/jsaddons'),
    wpsBackupRoot: join(home, 'Library/Application Support/Connector Suite/backups/wps-jsaddons'),
  };
}

/** 把还不存在的路径按"最近的已存在祖先 + 剩余部分"规范化，解析掉符号链接与 .. 。 */
function canonicalPath(target) {
  let ancestor = target;
  while (!existsSync(ancestor) && dirname(ancestor) !== ancestor) ancestor = dirname(ancestor);
  // 用 path.relative 而不是切片再拼：Windows 的分隔符是 \，切片拼接会算错祖先关系。
  return resolve(realpathSync(ancestor), relative(ancestor, target));
}

/** child 是否等于 parent 或位于 parent 之内。跨平台，大小写按平台规则比较。 */
function isSameOrInside(child, parent) {
  const rel = relative(parent, child);
  return rel === '' || (!rel.startsWith(`..${sep}`) && rel !== '..' && !isAbsolute(rel));
}

function samePath(a, b) {
  return isSameOrInside(a, b) && isSameOrInside(b, a);
}

/**
 * 按主目录算出所有目标位置，并确认证书目录是本插件专属目录。
 * 两条安全校验都用 path.relative 判断祖先关系，Windows 上同样成立：
 *   1. 不得指向旧版 Office Connector 目录；
 *   2. 必须正好是本插件专属目录下的 certs。
 */
/**
 * 只算 WPS 注册需要的两个路径，不做证书目录校验。
 * WPS-only 入口必须能在证书目录本身有问题（例如被指到旧版目录）时照常工作，
 * 否则"修 WPS 注册"会被一个跟它无关的证书路径问题挡住。
 */
export function resolveWpsPaths(home) {
  const layout = pathLayout(home);
  return { home: layout.home, wpsJsaddons: layout.wpsJsaddons, wpsBackupRoot: layout.wpsBackupRoot };
}

export function resolvePaths(home) {
  const layout = pathLayout(home);
  const canonical = canonicalPath(layout.certDir);
  const canonicalLegacy = canonicalPath(layout.legacyRoot);
  if (isSameOrInside(canonical, canonicalLegacy)) throw new Error('拒绝使用旧版 Office Connector 证书目录');
  const dedicatedRoot = canonicalPath(layout.dedicatedRoot);
  if (!samePath(canonical, join(dedicatedRoot, 'certs'))) throw new Error('证书目录必须为本插件专属 certs 目录，不得指向其他路径');
  return {
    home: layout.home,
    certDir: layout.certDir,
    certSettingsPath: layout.certSettingsPath,
    certBackupRoot: layout.certBackupRoot,
    officeWef: layout.officeWef,
    officeRegistryKey: layout.officeRegistryKey,
    wpsJsaddons: layout.wpsJsaddons,
    wpsBackupRoot: layout.wpsBackupRoot,
  };
}

const OFFICE_ID = 'd3b27f09-502e-4677-a0e9-906c2b135de5';
const OFFICE_FILE = 'connector-suite-dsh.xml';

/**
 * 解析 Office 加载项的注册表键。
 *
 * Windows 上 Office 不靠 wef 目录发现清单，而是读
 * HKCU\SOFTWARE\Microsoft\Office\16.0\Wef\Developer 下"值名 = 清单 <Id>、值 = 清单绝对路径"。
 * 清单文件仍然落盘（注册表指过去），两者缺一不可。
 * 只用内置的 powershell.exe，不引依赖；脚本用 -EncodedCommand 下发，路径里的引号和中文都安全。
 *
 * 只接受 HKCU：HKLM 既要管理员权限，也不是本插件该写的地方。
 * 显式传 home（离线测试、隔离验证）时改用一个按 home 派生的沙箱键，
 * 绝不碰用户真实的 Wef\Developer —— 测试写进去的值会在 Office 里变成一条悬空注册。
 */
const DEFAULT_OFFICE_REGISTRY_KEY = 'HKCU:\\SOFTWARE\\Microsoft\\Office\\16.0\\Wef\\Developer';
const SANDBOX_REGISTRY_ROOT = 'HKCU:\\SOFTWARE\\ConnectorSuiteDSH\\Sandbox';

function resolveOfficeRegistryKey(home) {
  const override = process.env.CONNECTOR_SUITE_DSH_OFFICE_REGISTRY_KEY;
  if (override && !/^HKCU:\\/i.test(override)) {
    throw new Error('CONNECTOR_SUITE_DSH_OFFICE_REGISTRY_KEY 只能指向 HKCU 下的键');
  }
  if (override) return override;
  if (home === undefined) return DEFAULT_OFFICE_REGISTRY_KEY;
  const digest = createHash('sha256').update(String(home)).digest('hex').slice(0, 16);
  return `${SANDBOX_REGISTRY_ROOT}\\${digest}`;
}

function psQuote(value) {
  return `'${String(value).replace(/'/g, "''")}'`;
}

async function runWindowsRegistryScript(lines) {
  const script = ["$ErrorActionPreference = 'Stop'", ...lines].join('\n');
  const r = await tryRun('powershell.exe', [
    '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-STA', '-EncodedCommand',
    Buffer.from(script, 'utf16le').toString('base64'),
  ], { windowsHide: true, timeout: 60000, maxBuffer: 1024 * 1024 });
  const raw = String(r.stdout || '').trim();
  const line = raw.split(/\r?\n/).map((s) => s.trim()).filter(Boolean).pop() || '';
  let parsed = null;
  try { parsed = JSON.parse(Buffer.from(line, 'base64').toString('utf8')); } catch { parsed = null; }
  // 调用失败（powershell 起不来、超时、输出不是 base64 JSON）与脚本自己报的业务结果必须分开，
  // 否则读脚本那种不带 ok 字段的返回会被误判成失败。
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    return { invocationFailed: true, reason: `无法调用 Windows 注册表脚本：${String(r.stderr || r.stdout || '').trim().slice(0, 300) || `退出码 ${r.code}`}` };
  }
  return parsed;
}

/** 读注册表里本插件 Id 指向的清单路径；没有该值返回 { exists:false }，调用失败返回 { error }。 */
async function readOfficeRegistryValue(registryKey) {
  if (!IS_WINDOWS) return null;
  const r = await runWindowsRegistryScript([
    `$path = ${psQuote(registryKey)}`,
    `$name = ${psQuote(OFFICE_ID)}`,
    '$exists = $false; $value = $null',
    'if (Test-Path -LiteralPath $path) { $key = Get-Item -LiteralPath $path -ErrorAction Stop; if ($key.GetValueNames() -contains $name) { $exists = $true; if ($key.GetValueKind($name) -ne [Microsoft.Win32.RegistryValueKind]::String) { throw "注册表值类型不是 REG_SZ，拒绝操作" }; $value = [string]$key.GetValue($name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames) } }',
    '$json = [ordered]@{ exists = $exists; value = $value } | ConvertTo-Json -Compress',
    '[Console]::Out.Write([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($json)))',
  ]);
  if (r.invocationFailed) return { error: r.reason };
  return { exists: r.exists === true, value: r.exists === true ? String(r.value ?? '') : null };
}

/** 仅当清单仍是本次内容时尝试回滚；检查与修改不原子，仍有竞态。 */
export async function rollbackOfficeManifestIfUnchanged(item, installedText) {
  const current = await lstat(item.target);
  if (current.isSymbolicLink() || !current.isFile() || await readFile(item.target, 'utf8') !== installedText) {
    throw new Error('Office 清单已被其他操作修改，跳过回滚');
  }
  if (item.before !== null) await atomicWpsWrite(item.dir, item.target, item.before);
  else await unlink(item.target);
}

/** 写前复查原值；复查与写入不是原子操作，不能消除两者之间的竞态。 */
export async function writeOfficeRegistryValue(registryKey, manifestPath, previous, run = runWindowsRegistryScript) {
  const r = await run([
    `$path = ${psQuote(registryKey)}`,
    `$name = ${psQuote(OFFICE_ID)}`,
    `$value = ${psQuote(manifestPath)}`,
    `$expectedExists = ${previous === null ? '$false' : '$true'}`,
    `$expected = ${psQuote(previous ?? '')}`,
    '$exists = $false; $current = $null',
    'if (Test-Path -LiteralPath $path) { $key = Get-Item -LiteralPath $path -ErrorAction Stop; if ($key.GetValueNames() -contains $name) { $exists = $true; if ($key.GetValueKind($name) -ne [Microsoft.Win32.RegistryValueKind]::String) { throw "注册表值类型不是 REG_SZ，拒绝操作" }; $current = [string]$key.GetValue($name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames) } }',
    'if (($exists -ne $expectedExists) -or ($exists -and -not [string]::Equals($current, $expected, [StringComparison]::Ordinal))) { $result = [ordered]@{ ok = $false; conflict = $true; reason = "注册表在写入前已变化，拒绝覆盖" } } else {',
    '  if (-not (Test-Path -LiteralPath $path)) { New-Item -Path $path -Force | Out-Null }',
    '  New-ItemProperty -Path $path -Name $name -Value $value -PropertyType String -Force | Out-Null',
    '  $after = [string](Get-ItemProperty -Path $path -Name $name -ErrorAction Stop).$name',
    '  $result = [ordered]@{ ok = [string]::Equals($after, $value, [StringComparison]::Ordinal); value = $after }',
    '}',
    '$json = $result | ConvertTo-Json -Compress',
    '[Console]::Out.Write([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($json)))',
  ]);
  if (r.invocationFailed) return { ok: false, reason: r.reason };
  if (r.conflict) return { ok: false, conflict: true, reason: r.reason };
  if (r.ok !== true) return { ok: false, reason: `注册表回读与写入值不一致：${r.value}` };
  return { ok: true };
}

/** 统一的成功输出行。PowerShell 不用反斜杠转义双引号，所以 JSON 一律用单引号包。 */
const PS_OK_LINE = "[Console]::Out.Write([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('{\"ok\":true}')))";

/**
 * 回滚注册表：原本没有就删掉值，原本有就写回旧值。
 * 写完必须回读校验——这一步以前是"发出去就不管"，脚本解析失败时回滚会静默失效。
 */
export async function restoreOfficeRegistryValue(registryKey, previous, installed, run = runWindowsRegistryScript) {
  // 只在当前值仍是本次写入值时恢复；检查和修改之间仍存在非原子竞态。
  const r = await run([
    `$path = ${psQuote(registryKey)}`, `$name = ${psQuote(OFFICE_ID)}`,
    `$installed = ${psQuote(installed)}`, `$previous = ${psQuote(previous ?? '')}`,
    `$previousExists = ${previous === null ? '$false' : '$true'}`,
    '$exists = $false; $current = $null',
    'if (Test-Path -LiteralPath $path) { $key = Get-Item -LiteralPath $path -ErrorAction Stop; if ($key.GetValueNames() -contains $name) { $exists = $true; if ($key.GetValueKind($name) -ne [Microsoft.Win32.RegistryValueKind]::String) { throw "注册表值类型不是 REG_SZ，拒绝回滚" }; $current = [string]$key.GetValue($name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames) } }',
    'if (($exists -eq $previousExists) -and (-not $exists -or [string]::Equals($current, $previous, [StringComparison]::Ordinal))) { $result = [ordered]@{ ok = $true; unchanged = $true } }',
    'elseif (-not $exists -or -not [string]::Equals($current, $installed, [StringComparison]::Ordinal)) { $result = [ordered]@{ ok = $false; conflict = $true; reason = "注册表已被其他操作修改，跳过回滚" } }',
    'else {',
    previous === null ? '  Remove-ItemProperty -LiteralPath $path -Name $name -ErrorAction Stop' : '  New-ItemProperty -Path $path -Name $name -Value $previous -PropertyType String -Force | Out-Null',
    '  $key = Get-Item -LiteralPath $path -ErrorAction Stop; $exists = $key.GetValueNames() -contains $name; $current = if ($exists) { [string]$key.GetValue($name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames) } else { $null }',
    '  $result = [ordered]@{ ok = (($exists -eq $previousExists) -and (-not $exists -or [string]::Equals($current, $previous, [StringComparison]::Ordinal))); reason = "注册表回滚后状态不符" }',
    '}',
    '$json = $result | ConvertTo-Json -Compress',
    '[Console]::Out.Write([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($json)))',
  ]);
  if (r.invocationFailed) return { ok: false, reason: r.reason };
  return r.ok === true ? { ok: true } : { ok: false, reason: r.reason || '注册表回滚失败', conflict: r.conflict === true };
}

/**
 * 清掉隔离 home 对应的沙箱注册表键（测试收尾用）。
 * 只删本插件自己的沙箱键，不碰 Wef\Developer。删完回读确认键确实没了。
 */
export async function pruneOfficeRegistrySandbox(home) {
  if (!IS_WINDOWS || home === undefined) return false;
  const key = resolveOfficeRegistryKey(home);
  if (!key.toLowerCase().startsWith(`${SANDBOX_REGISTRY_ROOT.toLowerCase()}\\`)) return false;
  const r = await runWindowsRegistryScript([
    `$path = ${psQuote(key)}`,
    'if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }',
    PS_OK_LINE,
  ]);
  if (r.invocationFailed || r.ok !== true) return false;
  const check = await runWindowsRegistryScript([
    `$path = ${psQuote(key)}`,
    '$json = [ordered]@{ gone = -not (Test-Path -LiteralPath $path) } | ConvertTo-Json -Compress',
    '[Console]::Out.Write([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($json)))',
  ]);
  return check.invocationFailed ? false : check.gone === true;
}

const stamp = () => new Date().toISOString().replace(/[:.]/g, '-');
const shortStamp = () => new Date().toISOString().replace(/[-:T]/g, '').slice(0, 12);

/** 执行外部命令，失败不抛，返回 { ok, stdout, stderr, code }。 */
async function tryRun(cmd, args, opts = {}) {
  try {
    const { stdout, stderr } = await run(cmd, args, { encoding: 'utf8', ...opts });
    return { ok: true, stdout: stdout ?? '', stderr: stderr ?? '', code: 0 };
  } catch (error) {
    return { ok: false, stdout: error.stdout ?? '', stderr: error.stderr ?? String(error?.message || error), code: error.code ?? 1 };
  }
}

async function backupFile(path, backupDir) {
  if (!existsSync(path)) return false;
  await mkdir(backupDir, { recursive: true });
  const target = join(backupDir, basename(path));
  if (existsSync(target)) return false;
  await copyFile(path, target);
  return true;
}

// ───────────────────────── 第 1 步：证书 ─────────────────────────

const CERT_FILES = ['localhost-key.pem', 'localhost.pem', 'office-connector-rootCA-key.pem', 'office-connector-rootCA.pem'];

// Windows 上的证书物料是 PFX + 导出的根证书 CER，不导 PEM：
// PowerShell 5.1 的 RSA 没有 ExportPkcs8PrivateKey/ExportPkcs1PrivateKey，从 PFX 导 PKCS#8 PEM 走不通。
const WINDOWS_CERT_FILES = ['localhost.pfx', 'connector-suite-dsh-root-ca.cer'];
/** 根证书文件名：macOS 是 PEM，Windows 是导出的 CER。 */
const rootCertFileName = () => (IS_WINDOWS ? 'connector-suite-dsh-root-ca.cer' : 'office-connector-rootCA.pem');

async function fileSha256(path) {
  try { return createHash('sha256').update(await readFile(path)).digest('hex'); }
  catch (error) { if (error.code === 'ENOENT') return ''; throw error; }
}

/**
 * 调用随插件分发的 PowerShell 证书脚本。
 * 脚本永远 exit 0，结果是 base64(JSON)（避免控制台代码页把中文路径弄成乱码）。
 */
async function runWindowsCertScript(action, paths, extra = {}) {
  const args = ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', WINDOWS_CERT_SCRIPT,
    '-Action', action, '-CertDir', paths.certDir, '-SettingsPath', paths.certSettingsPath];
  if (extra.backupRoot) args.push('-BackupRoot', extra.backupRoot);
  if (extra.expectedPfx) args.push('-ExpectedPfxSha256', extra.expectedPfx);
  if (extra.expectedRootCer) args.push('-ExpectedRootCerSha256', extra.expectedRootCer);
  if (extra.expectedSettings) args.push('-ExpectedSettingsSha256', extra.expectedSettings);
  // TrustConfirmed 专用：用户核验并确认的那个根证书 SHA-1 指纹，脚本逐项比对一致才写根存储。
  if (extra.expectedRootThumbprint) args.push('-ExpectedRootThumbprint', extra.expectedRootThumbprint);
  const r = await tryRun('powershell.exe', args, { windowsHide: true, timeout: 180000, maxBuffer: 4 * 1024 * 1024 });
  const raw = String(r.stdout || '').trim();
  const line = raw.split(/\r?\n/).map((s) => s.trim()).filter(Boolean).pop() || '';
  let parsed = null;
  try { parsed = JSON.parse(Buffer.from(line, 'base64').toString('utf8')); } catch { parsed = null; }
  if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
    const detail = String(r.stderr || r.stdout || '').trim().slice(0, 300) || `退出码 ${r.code}`;
    return { ok: false, invocationFailed: true, reason: `无法调用 Windows 证书脚本：${detail}` };
  }
  return parsed;
}

async function windowsCertSnapshot(paths) {
  return {
    pfx: await fileSha256(join(paths.certDir, 'localhost.pfx')),
    rootCer: await fileSha256(join(paths.certDir, 'connector-suite-dsh-root-ca.cer')),
    settings: await fileSha256(paths.certSettingsPath),
  };
}

/** Windows：证书齐全性、链完整性、有效期与信任状态全部由脚本读取真实证书存储判断。 */
async function inspectCertWindows(home) {
  let paths;
  try { paths = resolvePaths(home); } catch (error) { return { state: 'error', reason: error.message }; }
  const r = await runWindowsCertScript('Inspect', paths);
  if (r.invocationFailed) return { state: 'error', reason: r.reason };
  const state = ['missing', 'invalid', 'ready', 'untrusted'].includes(r.state) ? r.state : 'invalid';
  return { state, reason: r.reason || null, rootThumbprint: r.rootThumbprint ?? null, leafThumbprint: r.leafThumbprint ?? null };
}

/** 检查证书是否齐全、私钥与证书是否配对、证书链是否有效、是否快过期。 */
async function inspectCertDarwin(home, certDir) {
  const dir = certDir || resolvePaths(home).certDir;
  const key = join(dir, 'localhost-key.pem');
  const cert = join(dir, 'localhost.pem');
  const caKey = join(dir, 'office-connector-rootCA-key.pem');
  const caCert = join(dir, 'office-connector-rootCA.pem');

  if (!CERT_FILES.every((f) => existsSync(join(dir, f)))) return { state: 'missing' };

  const pubOfKey = await tryRun('openssl', ['pkey', '-in', key, '-pubout']);
  const pubOfCert = await tryRun('openssl', ['x509', '-in', cert, '-pubkey', '-noout']);
  if (!pubOfKey.ok || !pubOfCert.ok) return { state: 'invalid', reason: '无法读取证书或私钥' };

  const keyHash = createHash('sha256').update(pubOfKey.stdout).digest('hex');
  const certHash = createHash('sha256').update(pubOfCert.stdout).digest('hex');
  if (keyHash !== certHash) return { state: 'invalid', reason: 'localhost 私钥与证书不配对' };

  const caPubKey = await tryRun('openssl', ['pkey', '-in', caKey, '-pubout']);
  const caPubCert = await tryRun('openssl', ['x509', '-in', caCert, '-pubkey', '-noout']);
  if (!caPubKey.ok || !caPubCert.ok) return { state: 'invalid', reason: '无法读取根证书' };
  if (createHash('sha256').update(caPubKey.stdout).digest('hex') !== createHash('sha256').update(caPubCert.stdout).digest('hex')) {
    return { state: 'invalid', reason: '根证书私钥与证书不配对' };
  }

  const chain = await tryRun('openssl', ['verify', '-CAfile', caCert, cert]);
  if (!chain.ok) return { state: 'invalid', reason: '证书链校验失败' };

  // 86400 秒内过期视为不可用
  for (const [label, file] of [['根证书', caCert], ['localhost 证书', cert]]) {
    const fresh = await tryRun('openssl', ['x509', '-checkend', '86400', '-noout', '-in', file]);
    if (!fresh.ok) return { state: 'invalid', reason: `${label}已过期或 24 小时内过期` };
  }

  const trusted = await tryRun('security', ['verify-cert', '-c', cert, '-p', 'ssl', '-s', 'localhost']);
  return { state: trusted.ok ? 'ready' : 'untrusted', reason: trusted.ok ? null : '系统尚未信任该证书' };
}

const OWNED_CERT_ENTRIES = new Set([...CERT_FILES, 'localhost.csr', 'localhost-openssl.cnf', 'localhost-v3.ext', 'office-connector-rootCA.srl']);
// Windows 上证书目录里只允许这两样；脚本自己产生的 *.tmp 临时文件在脚本内清理，
// 这里若撞见残留临时文件同样拒绝替换，交由用户查看。
const OWNED_CERT_ENTRIES_WINDOWS = new Set(WINDOWS_CERT_FILES);

/** 检查目标证书目录是否为非符号链接目录，且仅含本插件自有普通文件。 */
async function verifyOwnedCertDir(dir) {
  const owned = IS_WINDOWS ? OWNED_CERT_ENTRIES_WINDOWS : OWNED_CERT_ENTRIES;
  let st;
  try { st = await lstat(dir); } catch (e) { if (e?.code === 'ENOENT') return { exists: false, ok: true }; throw e; }
  // junction 与目录符号链接在 Windows 上 lstat().isSymbolicLink() 同样为 true（真机实测）。
  if (st.isSymbolicLink() || !st.isDirectory()) return { exists: true, ok: false, reason: '证书目录为符号链接或非目录，拒绝替换' };
  const entries = await readdir(dir, { withFileTypes: true });
  for (const entry of entries) {
    if (!owned.has(entry.name) || entry.isSymbolicLink() || !entry.isFile()) {
      return { exists: true, ok: false, reason: '证书目录包含非本插件文件，拒绝替换目录' };
    }
  }
  return { exists: true, ok: true };
}

/** 按平台分派证书状态检查。 */
async function inspectCert(home, certDir) {
  return IS_WINDOWS ? inspectCertWindows(home) : inspectCertDarwin(home, certDir);
}

/** 生成根证书和 localhost 证书。已有且有效时跳过。 */
async function ensureCertMaterialDarwin(home) {
  const paths = resolvePaths(home);
  const dir = paths.certDir;
  const before = await inspectCert(home);
  if (before.state === 'ready' || before.state === 'untrusted') return { generated: false, state: before.state };
  const preCheck = await verifyOwnedCertDir(dir);
  if (!preCheck.ok) return { generated: false, state: 'error', reason: preCheck.reason };
  await mkdir(dirname(dir), { recursive: true, mode: 0o700 });
  const stage = await mkdtemp(join(dirname(dir), '.connector-suite-cert-'));
  await chmod(stage, 0o700);
  try {
  const key = join(stage, 'localhost-key.pem');
  const cert = join(stage, 'localhost.pem');
  const caKey = join(stage, 'office-connector-rootCA-key.pem');
  const caCert = join(stage, 'office-connector-rootCA.pem');
  const csr = join(stage, 'localhost.csr');
  const conf = join(stage, 'localhost-openssl.cnf');
  const ext = join(stage, 'localhost-v3.ext');

  await writeFile(conf, `[req]\ndefault_bits = 2048\nprompt = no\ndefault_md = sha256\ndistinguished_name = dn\n\n[dn]\nCN = localhost\n`);
  await writeFile(ext, `[v3_req]\nsubjectAltName = @alt_names\nkeyUsage = digitalSignature, keyEncipherment\nextendedKeyUsage = serverAuth\nbasicConstraints = CA:FALSE\n\n[alt_names]\nDNS.1 = localhost\nIP.1 = 127.0.0.1\nIP.2 = ::1\n`);

  const steps = [
    ['openssl', ['req', '-x509', '-nodes', '-days', '3650', '-newkey', 'rsa:2048', '-keyout', caKey, '-out', caCert, '-subj', '/CN=Connector Suite Office Local Root CA']],
    ['openssl', ['genrsa', '-out', key, '2048']],
    ['openssl', ['req', '-new', '-key', key, '-out', csr, '-config', conf]],
    ['openssl', ['x509', '-req', '-days', '825', '-in', csr, '-CA', caCert, '-CAkey', caKey, '-CAcreateserial', '-out', cert, '-extfile', ext, '-extensions', 'v3_req']],
  ];
  for (const [cmd, args] of steps) {
    const r = await tryRun(cmd, args);
    if (!r.ok) return { generated: false, state: 'error', reason: `${cmd} 失败：${r.stderr.trim().slice(0, 200)}` };
  }

  await chmod(caKey, 0o600); await chmod(key, 0o600);
  await chmod(caCert, 0o644); await chmod(cert, 0o644);

  const after = await inspectCertDarwin(home, stage);
  if (after.state === 'invalid' || after.state === 'missing') return { generated: true, state: 'error', reason: `生成后校验未通过：${after.reason || '材料缺失'}` };
  // 再次核验目标目录状态，缩短 TOCTOU 窗口并在移入隔离备份目录后二次校验。
  const reCheck = await verifyOwnedCertDir(dir);
  if (!reCheck.ok) return { generated: false, state: 'error', reason: reCheck.reason };
  let backupDir = null;
  if (reCheck.exists) {
    await mkdir(paths.certBackupRoot, { recursive: true, mode: 0o700 });
    const backupHolder = await mkdtemp(join(paths.certBackupRoot, 'previous-'));
    await chmod(backupHolder, 0o700);
    backupDir = join(backupHolder, 'certs');
    await rename(dir, backupDir);
    const postMoveCheck = await verifyOwnedCertDir(backupDir);
    if (!postMoveCheck.ok) {
      await rename(backupDir, dir);
      await rm(backupHolder, { recursive: true, force: true });
      return { generated: false, state: 'error', reason: postMoveCheck.reason };
    }
  }
  try { await rename(stage, dir); }
  catch (error) { if (backupDir && !existsSync(dir)) await rename(backupDir, dir); throw error; }
  return { generated: true, state: after.state, backupDir };
  } finally { await rm(stage, { recursive: true, force: true }); }
}

/** 尝试在登录钥匙串里信任根证书。不代劳需要管理员密码的动作。 */
async function trustCertDarwin(home) {
  const paths = resolvePaths(home);
  const caCert = join(paths.certDir, 'office-connector-rootCA.pem');
  const loginKeychain = join(paths.home, 'Library/Keychains/login.keychain-db');
  const r = await tryRun('security', ['add-trusted-cert', '-d', '-r', 'trustRoot', '-k', loginKeychain, caCert]);
  const verify = await tryRun('security', ['verify-cert', '-c', join(paths.certDir, 'localhost.pem'), '-p', 'ssl', '-s', 'localhost']);
  if (verify.ok) return { ok: true, method: 'login-keychain' };
  return {
    ok: false,
    method: null,
    reason: r.ok ? '登录钥匙串信任不足' : `登录钥匙串写入失败：${r.stderr.trim().slice(0, 200)}`,
    needsAdmin: true,
  };
}

/**
 * Windows：证书由 PowerShell 在 CurrentUser\My 里生成，导出 localhost.pfx 与根证书 CER，
 * 并把根证书写进 CurrentUser\Root（不需要管理员权限）。
 * 幂等、回滚、备份、并发变更检测全部在脚本里完成；这里只做目录所有权预检与结果转译。
 */
async function ensureCertMaterialWindows(home) {
  const paths = resolvePaths(home);
  const before = await inspectCertWindows(home);
  if (before.state === 'ready' || before.state === 'untrusted') return { generated: false, state: before.state, reason: before.reason, rootThumbprint: before.rootThumbprint ?? null };
  const preCheck = await verifyOwnedCertDir(paths.certDir);
  if (!preCheck.ok) return { generated: false, state: 'error', reason: preCheck.reason };
  // 备份根不能落在旧版目录里，也不能落在证书目录里（否则备份会把证书自己备份进去）。
  const layout = pathLayout(home);
  if (isSameOrInside(paths.certBackupRoot, layout.legacyRoot) || isSameOrInside(paths.certBackupRoot, paths.certDir)) {
    return { generated: false, state: 'error', reason: '备份目录不能落在旧版目录或证书目录内，拒绝写入' };
  }
  await mkdir(paths.certBackupRoot, { recursive: true });
  // 把当前文件指纹交给脚本，脚本写入前逐个比对，配置期间被外部改动就中止并回滚。
  const snapshot = await windowsCertSnapshot(paths);
  const r = await runWindowsCertScript('Ensure', paths, {
    backupRoot: paths.certBackupRoot,
    expectedPfx: snapshot.pfx,
    expectedRootCer: snapshot.rootCer,
    expectedSettings: snapshot.settings,
  });
  if (r.invocationFailed) return { generated: false, state: 'error', reason: r.reason };
  if (r.ok !== true) {
    const cleanup = r.cleanupStatus === 'failed' ? `；回滚未完成：${(r.cleanupErrors || []).join('；')}` : '；已回滚本次写入';
    return { generated: false, state: 'error', reason: `${r.operation ? `${r.operation} 失败：` : ''}${r.reason || '未知错误'}${cleanup}`, backupDir: r.backupDir || null };
  }
  // 脚本自报生成后状态；再做一次独立 Inspect 复核，不采信脚本自己的结论。
  const after = await inspectCertWindows(home);
  if (after.state === 'invalid' || after.state === 'missing' || after.state === 'error') {
    return { generated: true, state: 'error', reason: `生成后校验未通过：${after.reason || after.state}`, backupDir: r.backupDir || null };
  }
  return {
    generated: r.generated === true,
    state: after.state,
    reason: after.reason || r.trustError || null,
    backupDir: r.backupDir || null,
    rootThumbprint: after.rootThumbprint,
    leafThumbprint: after.leafThumbprint,
  };
}

/**
 * Windows：把根证书写进 CurrentUser\Root（只写当前用户存储，不需要管理员权限）。
 * 由面板「一键配置」在用户明确点击后调用；写失败时返回具体原因并给出手工路径。
 * 注意：certutil -user -addstore 这条新路径尚未在真实 Windows 上复跑。
 */
async function trustCertWindows(home) {
  const paths = resolvePaths(home);
  const r = await runWindowsCertScript('Trust', paths);
  if (r.invocationFailed) return { ok: false, method: null, reason: r.reason, needsAdmin: false };
  if (r.ok === true) return { ok: true, method: r.method || 'current-user-root', alreadyTrusted: r.alreadyTrusted === true };
  return { ok: false, method: null, reason: r.reason || '写入 CurrentUser\\Root 失败', needsAdmin: r.needsAdmin === true, needsManual: r.needsManual === true };
}

/**
 * Windows：用户已经在界面上核验过 SHA-1 指纹并明确确认之后，把根证书写进 CurrentUser\Root。
 * 与 trustCertWindows 的区别：那个动作按设计永不代用户确认；这个动作要求调用方把
 * "用户确认的那个指纹"原样传进来，脚本比对一致才动手，且写完用 .NET 读回根存储复核。
 * 只写当前用户存储，不需要管理员权限。
 */
async function trustCertWindowsConfirmed(home, confirmedThumbprint) {
  let paths;
  try { paths = resolvePaths(home); } catch (error) { return { ok: false, method: null, reason: error.message, needsAdmin: false, needsManual: true }; }
  const r = await runWindowsCertScript('TrustConfirmed', paths, { expectedRootThumbprint: confirmedThumbprint });
  if (r.invocationFailed) return { ok: false, method: null, reason: r.reason, needsAdmin: false, needsManual: true };
  if (r.ok === true) return { ok: true, method: r.method || 'current-user-root', alreadyTrusted: r.alreadyTrusted === true, rootThumbprint: r.rootThumbprint ?? null };
  return { ok: false, method: null, reason: r.reason || '写入 CurrentUser\\Root 失败', needsAdmin: r.needsAdmin === true, needsManual: r.needsManual === true };
}

const ROOT_THUMBPRINT_RE = /^[0-9a-fA-F]{40}$/;

/**
 * 面板「信任根证书」动作。只在用户核验指纹并确认之后调用。
 * 指纹必须是 40 位十六进制 SHA-1；脚本侧还会再比对 certificate-settings.json 里记录的值。
 */
export async function trustRootCert(opts = {}) {
  const thumbprint = String(opts.thumbprint || '').trim().replace(/[\s:-]/g, '');
  if (!ROOT_THUMBPRINT_RE.test(thumbprint)) {
    return { ok: false, method: null, reason: '缺少有效的根证书 SHA-1 指纹（应为 40 位十六进制）', needsAdmin: false, needsManual: true };
  }
  if (!IS_WINDOWS) {
    return { ok: false, method: null, reason: '一键信任目前只支持 Windows；macOS 请在钥匙串访问里手动信任根证书', needsAdmin: false, needsManual: true };
  }
  return trustCertWindowsConfirmed(opts.home, thumbprint.toUpperCase());
}

async function ensureCertMaterial(home) {
  return IS_WINDOWS ? ensureCertMaterialWindows(home) : ensureCertMaterialDarwin(home);
}

async function trustCert(home) {
  return IS_WINDOWS ? trustCertWindows(home) : trustCertDarwin(home);
}

// ───────────────────────── 第 2 步：Office 加载项清单 ─────────────────────────

const ADDIN_ID_RE = /<Id>\s*([^<]+)\s*<\/Id>/i;

/** 把清单里的服务地址换成目标地址。清单只改地址，其余原样保留。 */
export function rewriteManifestBase(text, fromBase, toBase) {
  if (fromBase === toBase) return text;
  const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return text.replace(new RegExp(esc(fromBase), 'g'), toBase);
}

/**
 * 把清单里的服务地址统一换成目标地址。
 * 逐个改写会在改写链上串味（40116 → 40261 → 40260），所以合成一个正则一次替换完。
 */
function applyManifestBase(text, toBase) {
  const bases = [...new Set([DEFAULT_OFFICE_BASE_URL, ...LEGACY_OFFICE_BASE_URLS])]
    .filter((base) => base && base !== toBase);
  if (!bases.length) return text;
  const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // 长的排前面，避免短地址先吃掉长地址的前缀。
  const pattern = bases.sort((a, b) => b.length - a.length).map(esc).join('|');
  return text.replace(new RegExp(pattern, 'g'), toBase);
}

export async function installOfficeManifest({ manifestText, officeBaseUrl = DEFAULT_OFFICE_BASE_URL, home, dryRun = false, testHooks }) {
  const p = resolvePaths(home);
  let u; try { u = new URL(officeBaseUrl); } catch { u = null; }
  if (!u || u.protocol !== 'https:' || u.hostname !== 'localhost' || Number(u.port || 443) !== 40261 || u.username || u.password || u.pathname !== '/' || u.search || u.hash) return { ok: false, reason: 'Office 地址必须为 https://localhost:40261' };
  const matches = [...String(manifestText || '').matchAll(/<Id>\s*([^<]+)\s*<\/Id>/gi)];
  if (matches.length !== 1 || !/^[0-9a-f-]{36}$/i.test(matches[0][1].trim())) return { ok: false, reason: '清单 Id 无效或不唯一' };
  const text = applyManifestBase(manifestText.replace(matches[0][0], `<Id>${OFFICE_ID}</Id>`), officeBaseUrl);
  const results = [];
  // Preflight all locations before modifying any of them. Never move or overwrite foreign manifests.
  for (const dir of p.officeWef) {
    const target = join(dir, OFFICE_FILE);
    const files = existsSync(dir) ? await readdir(dir) : [];
    for (const file of files.filter((f) => f.toLowerCase().endsWith('.xml'))) {
      const existingPath = join(dir, file);
      // 符号链接（含 Windows 的 junction）和非普通文件一律先拒绝：读穿它等于把别处的文件
      // 当成本目录的清单，归属判断就不可靠了。
      try {
        const st = await lstat(existingPath);
        if (st.isSymbolicLink() || !st.isFile()) return { ok: false, reason: `拒绝读取符号链接或非普通文件：${existingPath}`, written: [] };
      } catch (error) { if (error?.code !== 'ENOENT') throw error; else continue; }
      let existing;
      try { existing = await readFile(existingPath, 'utf8'); }
      catch (error) {
        // 读不出来（被占用、指向目录、权限不足）就无法判断归属，按拒绝处理。
        return { ok: false, reason: `目录中的清单无法读取，拒绝继续：${existingPath}（${error.code || error.message}）`, written: [] };
      }
      const id = ADDIN_ID_RE.exec(existing)?.[1]?.trim();
      if (file !== OFFICE_FILE && id?.toLowerCase() === OFFICE_ID) return { ok: false, reason: `独立加载项 Id 已被其他清单占用：${file}`, written: [] };
      if (file === OFFICE_FILE && id?.toLowerCase() !== OFFICE_ID) return { ok: false, reason: `目标清单不属于本插件：${file}`, written: [] };
    }
    const before = await readOptional(target);
    results.push({ dir, target, before, changed: before !== text });
  }
  // Windows 还要过注册表这一关：Office 只认 HKCU\...\Wef\Developer 里"值名 = 清单 Id"的那条。
  // 同 Id 的旧条目如果指向一份真实存在、且不属于本插件的清单，一律拒绝覆盖；
  // 指向已不存在的路径（目录搬家后的残留）才允许接管，并记下旧值供回滚。
  const manifestPath = results[0]?.target;
  const registryKey = p.officeRegistryKey;
  let registryBefore = null;
  let registryChanged = false;
  if (IS_WINDOWS && manifestPath && registryKey) {
    const reg = await readOfficeRegistryValue(registryKey);
    if (reg?.error) return { ok: false, reason: reg.error };
    registryBefore = reg?.exists ? reg.value : null;
    if (registryBefore && !isAbsolute(registryBefore)) {
      return { ok: false, reason: `注册表中同一加载项 Id 的路径不是绝对路径，拒绝覆盖：${registryBefore}` };
    }
    if (registryBefore && !samePath(resolve(registryBefore), manifestPath)) {
      const foreign = await readOptional(registryBefore);
      if (foreign !== null) {
        const id = ADDIN_ID_RE.exec(foreign)?.[1]?.trim();
        if (basename(registryBefore) !== OFFICE_FILE || id?.toLowerCase() !== OFFICE_ID) {
          return { ok: false, reason: `注册表中同一加载项 Id 已指向其他清单，拒绝覆盖：${registryBefore}` };
        }
      }
    }
    registryChanged = registryBefore === null || !samePath(resolve(registryBefore), manifestPath);
  }
  const written = [];
  const applied = [];
  async function rollbackOfficeManifests() {
    const rolledBack = [];
    const rollbackErrors = [];
    for (const prev of applied.reverse()) {
      try {
        await rollbackOfficeManifestIfUnchanged(prev, text);
        rolledBack.push(prev.target);
      } catch (err) {
        rollbackErrors.push({ target: prev.target, reason: err.message });
      }
    }
    return { rolledBack, rollbackErrors };
  }
  // 回滚被跳过或失败的目标仍然保留本次写入的内容，必须如实报告，否则用户会误以为盘上什么都没写。
  const retainedWritten = (rb) => (rb.rollbackErrors.length ? written.filter((t) => !rb.rolledBack.includes(t)) : []);
  if (!dryRun) for (const item of results) {
    if (!item.changed) continue;
    try {
      await mkdir(item.dir, { recursive: true });
      try {
        if ((await lstat(item.target)).isSymbolicLink()) {
          const rb = await rollbackOfficeManifests();
          return { ok: false, reason: `拒绝覆盖符号链接清单：${item.target}${retainedWritten(rb).length ? '；部分清单未能回滚，本次写入内容仍在盘上' : ''}`, written: retainedWritten(rb), ...rb };
        }
      } catch (e) { if (e?.code !== 'ENOENT') throw e; }
      if (await readOptional(item.target) !== item.before) {
        const rb = await rollbackOfficeManifests();
        return { ok: false, reason: `Office 清单在配置期间已变化${retainedWritten(rb).length ? '；部分清单未能回滚，本次写入内容仍在盘上' : ''}`, written: retainedWritten(rb), ...rb };
      }
      if (item.before !== null) {
        const backup = await mkdtemp(join(item.dir, 'connector-suite-dsh-backup-'));
        await writeFile(join(backup, OFFICE_FILE), item.before, { flag: 'wx' });
      }
      await atomicWpsWrite(item.dir, item.target, text);
      applied.push(item);
      written.push(item.target);
    } catch (error) {
      const rb = await rollbackOfficeManifests();
      return { ok: false, reason: `Office 清单写入失败：${error.message}${retainedWritten(rb).length ? '；部分清单未能回滚，本次写入内容仍在盘上' : ''}`, written: retainedWritten(rb), ...rb };
    }
  }
  // 清单落盘之后再写注册表：注册表指向的文件必须已经存在，否则 Office 侧会拿到一条悬空注册。
  // 注册表写失败就把刚才写下的清单一并回滚，不留"清单在、注册没有"的半成品。
  if (!dryRun && IS_WINDOWS && manifestPath && registryKey && registryChanged) {
    const previous = registryBefore;
    if (testHooks?.beforeRegistryWrite) await testHooks.beforeRegistryWrite(manifestPath);
    // 测试钩子可以替换写入本身，用来验证"注册表写失败 → 清单回滚 + 注册表还原"这条路径。
    const reg = testHooks?.writeRegistry
      ? await testHooks.writeRegistry({ registryKey, manifestPath, previous })
      : await writeOfficeRegistryValue(registryKey, manifestPath, previous);
    if (!reg?.ok) {
      const rb = await rollbackOfficeManifests();
      // 写前冲突意味着本次没有写注册表，不能对他人的值执行回滚。
      const restored = reg?.conflict ? { ok: false, reason: '写前检测到冲突，未尝试回滚' } : await restoreOfficeRegistryValue(registryKey, previous, manifestPath);
      return {
        ok: false,
        reason: `注册表写入失败：${reg?.reason || '未知错误'}${restored.ok ? '（注册表已还原）' : `（注册表还原失败：${restored.reason}）`}${retainedWritten(rb).length ? '；部分清单未能回滚，本次写入内容仍在盘上' : ''}`,
        written: retainedWritten(rb),
        ...rb,
        registryRestored: restored.ok,
      };
    }
    // 再独立回读一次（写入函数内部的回读与写入在同一个进程里，不算独立校验）。
    const after = testHooks?.readRegistry
      ? await testHooks.readRegistry({ registryKey, manifestPath })
      : await readOfficeRegistryValue(registryKey);
    if (after?.error || after?.exists !== true || !samePath(resolve(String(after.value)), manifestPath)) {
      const rb = await rollbackOfficeManifests();
      const restored = await restoreOfficeRegistryValue(registryKey, previous, manifestPath);
      return {
        ok: false,
        reason: `注册表回读校验失败：${after?.error || after?.value || '值缺失'}${restored.ok ? '（注册表已还原）' : `（注册表还原失败：${restored.reason}）`}${retainedWritten(rb).length ? '；部分清单未能回滚，本次写入内容仍在盘上' : ''}`,
        written: retainedWritten(rb),
        ...rb,
        registryRestored: restored.ok,
      };
    }
  }
  return {
    ok: true,
    addinId: OFFICE_ID,
    written,
    registryChanged: IS_WINDOWS ? registryChanged : false,
    registryKey: IS_WINDOWS ? registryKey : null,
    results: results.map(({ before, target, ...r }) => r),
  };
}

// ───────────────────────── 第 3 步：WPS 加载项注册 ─────────────────────────

const WPS_DEFS = {
  wps: { name: 'connector_suite_dsh_wps_binding_v1', type: 'wps' },
  et: { name: 'connector_suite_dsh_et_binding_v1', type: 'et' },
};
const normalizeWpsUrl = (url) => String(url || '').replace(/\/+$/, '');
const isOwnedWpsEntry = (name) => Object.values(WPS_DEFS).some((def) => name === def.name);
const xmlEscape = (text) => text.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const xmlUnescape = (text) => text.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

/** 生成 authaddin.json 里某个加载项的键：名称与地址的 sha256 前 32 位。 */
export const wpsItemKey = (name, url) => createHash('sha256').update(`${name}|${url}`).digest('hex').slice(0, 32);

// 系统 xmllint 验证完整 XML；拒绝 DTD/实体声明，避免读取外部资源。
// Windows 没有 xmllint，改用随插件分发的零依赖校验器（同样拒绝 DOCTYPE/ENTITY）。
async function validWpsXml(text) {
  if (/<!\s*(?:DOCTYPE|ENTITY)\b/i.test(text)) return false;
  if (IS_WINDOWS) return isWellFormedXml(text);
  return new Promise((resolve) => {
    let child;
    try { child = spawn('/usr/bin/xmllint', ['--nonet', '--noout', '-'], { stdio: ['pipe', 'ignore', 'ignore'] }); }
    catch { resolve(false); return; }
    let settled = false;
    const finish = (ok) => { if (!settled) { settled = true; clearTimeout(timer); resolve(ok); } };
    const timer = setTimeout(() => { child.kill(); finish(false); }, 5000);
    child.on('error', () => finish(false));
    child.on('close', (code) => finish(code === 0));
    child.stdin.on('error', () => finish(false));
    child.stdin.end(text);
  });
}
async function readOptional(path) {
  try {
    const st = await lstat(path);
    if (st.isSymbolicLink() || !st.isFile()) throw new Error(`拒绝读取符号链接或非普通文件：${path}`);
    return await readFile(path, 'utf8');
  } catch (error) { if (error.code === 'ENOENT') return null; throw error; }
}
async function atomicWpsWrite(dir, path, text) {
  await mkdir(dir, { recursive: true });
  let mode = 0o600;
  try {
    const st = await lstat(path);
    if (st.isSymbolicLink() || !st.isFile()) throw new Error(`拒绝替换符号链接或非普通文件：${path}`);
    mode = st.mode & 0o7777;
  } catch (error) { if (error.code !== 'ENOENT') throw error; }
  const temp = join(dir, `.connector-suite-${basename(path)}-${process.pid}-${Math.random().toString(36).slice(2)}.tmp`);
  try { await writeFile(temp, text, { flag: 'wx', mode }); await chmod(temp, mode); await replaceFile(temp, path); }
  finally { await unlink(temp).catch(() => {}); }
}

/**
 * 原子替换目标文件。
 * Windows 上 rename 覆盖已存在文件可行（真机实测），但目标被 Office/WPS 占用时会 EBUSY/EPERM，
 * 所以 Windows 上对这两种错误做有限次重试；macOS 保持一次 rename 的原行为。
 */
async function replaceFile(temp, target) {
  if (!IS_WINDOWS) return rename(temp, target);
  let lastError;
  for (let attempt = 0; attempt < 5; attempt += 1) {
    try { return await rename(temp, target); }
    catch (error) {
      lastError = error;
      if (error.code !== 'EPERM' && error.code !== 'EBUSY' && error.code !== 'EACCES') throw error;
      await new Promise((r) => setTimeout(r, 200 * (attempt + 1)));
    }
  }
  throw new Error(`目标文件被其他程序占用，无法替换：${target}（${lastError.code}）`);
}

// 写入前先完整解析和备份；无法判断所有权或格式损坏时保留原文并停止。
export async function installWpsAddin({ wpsAddinUrl, home, testHooks, dryRun = false }) {
  const p = resolveWpsPaths(home);
  const dir = p.wpsJsaddons;
  const base = normalizeWpsUrl(wpsAddinUrl);
  if (!base) return { ok: false, reason: 'WPS 加载项地址为空' };
  const iconUrl = `${base}/images/connector.svg`;
  const publishPath = join(dir, 'publish.xml');
  const authPath = join(dir, 'authaddin.json');
  const publishBefore = await readOptional(publishPath);
  const authBefore = await readOptional(authPath);
  let publish = publishBefore ?? '<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n</jsplugins>\n';
  if (!/<jsplugins(?:\s[^>]*)?>/.test(publish) || !/<\/jsplugins>\s*$/.test(publish) || !(await validWpsXml(publish))) {
    return { ok: false, reason: 'publish.xml 格式无法识别，未修改' };
  }
  let data;
  try {
    data = authBefore === null ? {} : JSON.parse(authBefore);
    if (!data || typeof data !== 'object' || Array.isArray(data)) throw new Error();
    for (const section of ['wps', 'et']) {
      if (data[section] !== undefined && (!data[section] || typeof data[section] !== 'object' || Array.isArray(data[section]))) throw new Error();
      if (data[section]?.namelist !== undefined && typeof data[section].namelist !== 'string') throw new Error();
    }
  } catch {
    return { ok: false, reason: 'authaddin.json 格式无法识别，未修改' };
  }
  // 仅更新本插件独立名称；原版和其他加载项保持原样。
  publish = publish.replace(/^[ \t]*<jspluginonline\b[^>]*\/>(?:\r?\n)?/gm, (entry) => {
    const attr = (name) => { const m = new RegExp(`\\b${name}\\s*=\\s*(["'])(.*?)\\1`).exec(entry); return m ? xmlUnescape(m[2]) : ''; };
    return isOwnedWpsEntry(attr('name'), attr('url'), base) ? '' : entry;
  });
  // 不能安全识别的同名条目（例如行内或非自闭合 XML）拒绝操作，避免重复注册。
  if (Object.values(WPS_DEFS).some((def) => publish.includes(def.name))) {
    return { ok: false, reason: 'publish.xml 存在无法安全更新的同名入口，未修改' };
  }
  const entries = Object.values(WPS_DEFS).map((d) =>
    `    <jspluginonline type="${d.type}" image="${xmlEscape(iconUrl)}" name="${d.name}" debug="" icon="${xmlEscape(iconUrl)}" enable="enable" install="null" imageUrl="${xmlEscape(iconUrl)}" url="${xmlEscape(base)}/"/>`).join('\n');
  const publishAfter = publish.replace(/<\/jsplugins>\s*$/, `${entries}\n</jsplugins>\n`);
  if (!(await validWpsXml(publishAfter))) return { ok: false, reason: '生成的 publish.xml 格式无效，未修改' };
  for (const section of ['et', 'wps']) {
    const sec = data[section] ??= { namelist: '' };
    const def = WPS_DEFS[section];
    const removed = new Set();
    // authaddin.json 是 WPS 自己的运行状态缓存：加载项被 WPS 真正加载后，WPS 会把条目键换成
    // 它自己生成的随机串，并把 isload/mode 提升为 true/2、写入 md5。
    // 地址没变的本插件条目原样保留——重写成 mode:1/isload:false 的种子等于把 WPS 已确认的
    // 加载状态抹掉，用户下次打开 WPS 会被要求重新启用。
    // 地址变了的旧条目照旧清掉（换地址等于旧注册失效），只按"名称 + 地址都相同"保留。
    let keptKey = null;
    for (const [key, item] of Object.entries(sec)) {
      if (key === 'namelist' || !item || typeof item !== 'object' || !isOwnedWpsEntry(item.name, item.path, base)) continue;
      if (keptKey === null && item.name === def.name && item.path === base) { keptKey = key; continue; }
      removed.add(key);
      delete sec[key];
    }
    if (keptKey !== null) {
      const current = String(sec.namelist || '').split(';').filter(Boolean).filter((k) => !removed.has(k));
      if (removed.size || !current.includes(keptKey)) {
        sec.namelist = (current.includes(keptKey) ? current : [...current, keptKey]).join(';');
      }
      continue;
    }
    const key = wpsItemKey(def.name, base);
    if (Object.hasOwn(sec, key)) return { ok: false, reason: `authaddin.json 的 ${section} 键冲突，未修改` };
    sec[key] = { enable: true, icon: iconUrl, image: iconUrl, imageUrl: iconUrl,
      isload: false, md5: '', mode: 1, name: def.name, path: base };
    const current = String(sec.namelist || '').split(';').filter(Boolean).filter((k) => !removed.has(k) && k !== key);
    sec.namelist = [...current, key].join(';');
  }
  const authAfter = `${JSON.stringify(data, null, 4)}\n`;
  const publishChanged = publishAfter !== publishBefore;
  const authChanged = authAfter !== authBefore;
  if (!publishChanged && !authChanged) return { ok: true, dir, backupDir: null, publishChanged, authChanged };
  if (dryRun) return { ok: true, dir, backupDir: null, publishChanged, authChanged, dryRun: true };
  await mkdir(dir, { recursive: true });
  await mkdir(p.wpsBackupRoot, { recursive: true });
  const backupDir = await mkdtemp(join(p.wpsBackupRoot, `${shortStamp()}-`));
  // 按读取快照备份，不能把并发修改后的文件误当成原始备份。
  if (publishChanged && publishBefore !== null) await writeFile(join(backupDir, 'publish.xml'), publishBefore, { flag: 'wx', mode: 0o600 });
  if (authChanged && authBefore !== null) await writeFile(join(backupDir, 'authaddin.json'), authBefore, { flag: 'wx', mode: 0o600 });
  const files = [
    { path: publishPath, before: publishBefore, after: publishAfter, changed: publishChanged, written: false },
    { path: authPath, before: authBefore, after: authAfter, changed: authChanged, written: false },
  ];
  try {
    for (const file of files) {
      if (!file.changed) continue;
      if (testHooks?.beforeWrite) await testHooks.beforeWrite(basename(file.path));
      // 每次写入前重验两个文件，避免覆盖已观察到的并发变更。
      for (const current of files) {
        if (await readOptional(current.path) !== (current.written ? current.after : current.before)) {
          throw new Error(`${basename(current.path)} 在配置期间已变化`);
        }
      }
      await atomicWpsWrite(dir, file.path, file.after);
      file.written = true;
    }
  } catch (error) {
    const rollbackErrors = [];
    for (const file of files.filter((f) => f.written).reverse()) {
      try {
        // 外部已经修改过则绝不回滚覆盖它，保留备份供手工处理。
        if (await readOptional(file.path) !== file.after) { rollbackErrors.push(`${basename(file.path)} 已被外部修改`); continue; }
        if (file.before === null) await unlink(file.path);
        else await atomicWpsWrite(dir, file.path, file.before);
      } catch (e) { rollbackErrors.push(`${basename(file.path)}: ${e.message}`); }
    }
    return { ok: false, dir, backupDir, publishChanged: false, authChanged: false,
      reason: `WPS 配置未完成：${error.message}${rollbackErrors.length ? `；回滚未完成：${rollbackErrors.join('；')}` : '；已回滚本次写入'}` };
  }
  return { ok: true, dir, backupDir, publishChanged, authChanged };
}

// ───────────────────────── 总入口 ─────────────────────────

/**
 * 执行一次配置。
 * @param opts.officeBaseUrl  Office 加载项页面与接口的地址
 * @param opts.wpsAddinUrl    WPS 加载项页面地址
 * @param opts.manifestText   Office 加载项清单内容
 * @param opts.dryRun         只检查不写入
 */
export function untrustedCertificateGuidance(certPath, material, platform = process.platform) {
  const thumbprint = material.rootThumbprint;
  // 指纹口径必须与平台实际能核验的一致：macOS 不提供 SHA-1 指纹时不要再让用户去比对一个拿不到的值。
  const first = thumbprint
    ? `请先核验独立根证书 SHA-1 指纹：${thumbprint}；证书文件：${certPath}`
    : platform === 'darwin'
      ? `当前平台未提供独立根证书 SHA-1 指纹，请按下述钥匙串 SHA-256 指纹核验后再信任；证书文件：${certPath}`
      : `未能获取独立根证书 SHA-1 指纹，请勿盲目信任并先核验；证书文件：${certPath}`;
  return [
    first,
    ...(platform === 'darwin' ? ['可在 macOS 钥匙串访问的证书信息中查看 SHA-256 指纹，并与通过独立可信渠道取得的预期指纹比对；自行查看指纹本身不能证明证书可信。'] : []),
    // 下一步必须是能照抄的命令，而不是"请自行处理"。
    ...(platform === 'win32'
      ? ['核验无误后，在面板上点「我已核验指纹」→「确认信任」；或手动执行（只写当前用户存储，不需要管理员权限）：', `certutil -user -addstore -f Root "${certPath}"`]
      : ['核验无误后，在钥匙串访问里把该根证书设为「始终信任」。']),
    '手动信任核验后的根证书后，请重新运行完整配置。',
    ...(material.generated ? ['证书已生成，请重启 DSH 或插件以重新加载 HTTPS 监听。'] : []),
  ];
}

async function runSetupUnlocked(opts = {}) {
  // 平台分派：macOS 走 openssl + 钥匙串 + wef 目录；Windows 走 PowerShell 证书 + 注册表；
  // 其它平台没有可用的信任与注册路径，明确拒绝，不做任何写入。
  if (!IS_DARWIN && !IS_WINDOWS) {
    return { ok: false, code: 'UNSUPPORTED_PLATFORM', reason: `本配置仅支持 macOS 与 Windows，当前平台为 ${process.platform}` };
  }
  const officeBaseUrl = opts.officeBaseUrl || DEFAULT_OFFICE_BASE_URL;
  const wpsAddinUrl = opts.wpsAddinUrl || DEFAULT_WPS_ADDIN_URL;
  const dryRun = opts.dryRun === true;
  if (opts.scope !== 'wps') {
    let u; try { u = new URL(officeBaseUrl); } catch { u = null; }
    if (!u || u.protocol !== 'https:' || u.hostname !== 'localhost' || Number(u.port || 443) !== 40261 || u.username || u.password || u.pathname !== '/' || u.search || u.hash)
      return { ok: false, code: 'OFFICE_REGISTRATION_TARGET_MISMATCH', reason: 'Office 地址必须为 https://localhost:40261' };
  }
  const steps = [];
  const manual = [];
  const paths = opts.scope === 'wps' ? resolveWpsPaths(opts.home) : resolvePaths(opts.home);

  // WPS-only 必须在任何证书或 Office 检查前返回。
  if (opts.scope === 'wps') {
    const p = paths;
    if (dryRun) {
      const r = await installWpsAddin({ home: opts.home, wpsAddinUrl, dryRun: true });
      steps.push({ step: 'WPS 加载项', changed: false, ok: r.ok, note: r.ok ? `预检通过：${p.wpsJsaddons}` : r.reason });
    } else {
      const r = await installWpsAddin({ wpsAddinUrl, home: opts.home });
      steps.push({ step: 'WPS 加载项', changed: Boolean(r.publishChanged || r.authChanged), ok: r.ok, note: r.ok ? `publish.xml ${r.publishChanged ? '已更新' : '无需改动'}，authaddin.json ${r.authChanged ? '已更新' : '无需改动'}` : r.reason });
      if (r.ok) manual.push('完全退出 WPS 再重新打开，在"工具 → 开发工具 → 加载项"里启用');
    }
    return { ok: !steps.some((s) => s.ok === false), scope: 'wps', dryRun, wpsAddinUrl, steps, manual };
  }

  // Validate both shared-host targets before any certificate or registration writes.
  const officePreflight = await installOfficeManifest({ manifestText: opts.manifestText, officeBaseUrl, home: opts.home, dryRun: true });
  const wpsPreflight = await installWpsAddin({ wpsAddinUrl, home: opts.home, dryRun: true });
  if (!officePreflight.ok || !wpsPreflight.ok) return { ok: false, dryRun, steps: [
    { step: 'Office 预检', ok: officePreflight.ok, note: officePreflight.reason || '通过' },
    { step: 'WPS 预检', ok: wpsPreflight.ok, note: wpsPreflight.reason || '通过' },
  ], manual };
  // 1. 证书
  const certBefore = await inspectCert(opts.home);
  if (dryRun) {
    steps.push({ step: '证书', changed: false, state: certBefore.state, note: certBefore.reason || '检查完成' });
    if (certBefore.state === 'untrusted' || certBefore.state === 'missing' || certBefore.state === 'invalid') {
      manual.push('证书需要重新生成并信任');
    }
  } else if (certBefore.state === 'ready') {
    steps.push({ step: '证书', changed: false, state: 'ready', note: '已就绪且已被系统信任' });
  } else {
    const material = await ensureCertMaterial(opts.home);
    if (material.state === 'error') {
      steps.push({ step: '证书', changed: false, ok: false, state: 'error', note: material.reason });
      manual.push(`证书生成失败：${material.reason}`);
    } else if (material.state === 'ready') {
      steps.push({ step: '证书', changed: material.generated, state: 'ready', note: material.generated ? '已生成并已被信任' : '已就绪' });
    } else {
      const trust = await trustCert(opts.home);
      if (trust.ok) {
        steps.push({ step: '证书', changed: true, state: 'ready', note: IS_WINDOWS ? '已在 CurrentUser\\Root 中信任' : '已在登录钥匙串中信任' });
      } else {
        steps.push({ step: '证书', changed: material.generated, ok: false, state: 'untrusted', note: trust.reason });
        manual.push(...untrustedCertificateGuidance(join(paths.certDir, rootCertFileName()), material));
        if (IS_WINDOWS && trust.needsManual) {
          manual.push('双击根证书文件 →「安装证书」→「当前用户」→「将所有证书放入下列存储」→「受信任的根证书颁发机构」');
        }
      }
    }
  }

  // 2. Office 清单
  if (!opts.manifestText) {
    steps.push({ step: 'Office 加载项', changed: false, ok: false, note: '缺少清单内容' });
  } else if (dryRun) {
    steps.push({ step: 'Office 加载项', changed: false, note: `将写入 ${paths.officeWef.length} 个目录，地址 ${officeBaseUrl}${IS_WINDOWS ? '；并写入注册表 HKCU\\SOFTWARE\\Microsoft\\Office\\16.0\\Wef\\Developer' : ''}` });
  } else {
    const r = await installOfficeManifest({ manifestText: opts.manifestText, officeBaseUrl, home: opts.home });
    const officeNote = r.ok
      ? `清单 ${r.addinId} 已就位${IS_WINDOWS ? (r.registryChanged ? '，注册表已写入并回读校验' : '，注册表无需改动') : ''}`
      : `${r.reason}${r.written?.length ? `；已写入 ${r.written.length} 处，未自动回滚` : ''}`;
    steps.push({ step: 'Office 加载项', changed: r.ok ? (r.results.some((x) => x.changed) || r.registryChanged) : Boolean(r.written?.length), ok: r.ok, note: officeNote, detail: r.ok ? r.results : { written: r.written || [] } });
    if (r.ok) manual.push(IS_WINDOWS
      ? '打开 Excel 或 Word，在"插入 → 加载项 → 共享文件夹/开发人员加载项"里找到 Connector Suite DSH；首次会提示"信任此加载项"，点"信任"'
      : '打开 Excel 或 Word，在"插入 → 加载项"里找到 Connector Suite DSH 并点信任');
  }

  // 3. WPS 注册
  if (dryRun) {
    steps.push({ step: 'WPS 加载项', changed: false, note: `将写入 ${paths.wpsJsaddons}，地址 ${wpsAddinUrl}` });
  } else {
    const r = await installWpsAddin({ wpsAddinUrl, home: opts.home });
    steps.push({ step: 'WPS 加载项', changed: r.publishChanged || r.authChanged, ok: r.ok, note: r.ok ? `publish.xml ${r.publishChanged ? '已更新' : '无需改动'}，authaddin.json ${r.authChanged ? '已更新' : '无需改动'}` : r.reason });
    if (r.ok) manual.push('完全退出 WPS 再重新打开，在"工具 → 开发工具 → 加载项"里启用');
  }

  // 证书未信任或证书步骤失败都不阻断 Office 清单与 WPS 注册：这两步与证书信任没有依赖关系，
  // 先落地，再让面板把剩余项列出来。否则一次信任失败就等于整份配置一步都没写。
  if (!dryRun) manual.push('证书生成或更新后，插件会自动重试 HTTPS 监听；若 40261 仍未就绪，请重启插件或 DSH 后再检查状态。');
  const failed = steps.filter((s) => s.ok === false);
  return { ok: failed.length === 0, dryRun, officeBaseUrl, wpsAddinUrl, steps, manual };
}

// In-process serialization protects tool and panel entry points in this process.
let setupTail = Promise.resolve();
export function runSetup(opts = {}) {
  const result = setupTail.then(() => runSetupUnlocked(opts));
  setupTail = result.catch(() => {});
  return result;
}

/** 只检查当前状态，不做任何写入。给状态工具用。 */
export async function inspectSetup(opts = {}) {
  const p = opts.scope === 'wps' ? resolveWpsPaths(opts.home) : resolvePaths(opts.home);
  const wpsPublish = join(p.wpsJsaddons, 'publish.xml');
  const wpsAuth = join(p.wpsJsaddons, 'authaddin.json');
  let wpsRegistered = false;
  const wpsLoaded = { wps: false, et: false };
  if (existsSync(wpsPublish)) {
    try {
      const base = (opts.wpsAddinUrl || DEFAULT_WPS_ADDIN_URL).replace(/\/$/, '');
      const xml = await readOptional(wpsPublish);
      const valid = xml && await validWpsXml(xml);
      // 注册是否成立只看 publish.xml —— WPS 启动时读的就是它。
      // authaddin.json 是 WPS 自己的运行状态缓存：加载后它会把条目键换成自己生成的
      // 随机串、只保留当前用到的组件段、把 et 条目的 enable 写成 enable_dev。
      // 所以它不能当注册依据，只能用来报告"是否已加载"。
      wpsRegistered = Boolean(valid && ['et', 'wps'].every((section) => {
        const def = WPS_DEFS[section];
        const entries = [...xml.matchAll(/<jspluginonline\b[^>]*\/>/g)].filter(([entry]) =>
          entry.includes(`name="${def.name}"`) && entry.includes(`url="${xmlEscape(base)}/"`)
          && entry.includes(`type="${section}"`) && /\benable="enable(?:_dev)?"/.test(entry));
        return entries.length === 1;
      }));
      if (wpsRegistered && existsSync(wpsAuth)) {
        try {
          const data = JSON.parse(await readOptional(wpsAuth));
          for (const section of ['et', 'wps']) {
            const sec = data?.[section];
            if (!sec || typeof sec !== 'object') continue;
            const namelist = String(sec.namelist || '').split(';');
            // "已加载"必须是 WPS 自己提升后的状态：它加载完成才把 isload 置 true。
            // 本插件写入的种子条目也是 enable:true，只看 enable 会把"刚注册、还没被 WPS 加载"
            // 误报成"已加载"。
            wpsLoaded[section] = Object.entries(sec).some(([key, item]) => key !== 'namelist'
              && item && typeof item === 'object' && item.name === WPS_DEFS[section].name
              && item.path === base && item.enable === true && item.isload === true && namelist.includes(key));
          }
        } catch { /* cache damage must not invalidate publish.xml registration */ }
      }
    } catch { wpsRegistered = false; }
  }
  const wps = { publishExists: existsSync(wpsPublish), authExists: existsSync(wpsAuth), registered: wpsRegistered, loaded: wpsLoaded };
  if (opts.scope === 'wps') return { scope: 'wps', wps };
  const cert = await inspectCert(opts.home);
  const expectedManifest = opts.manifestText ? applyManifestBase(opts.manifestText.replace(ADDIN_ID_RE, `<Id>${OFFICE_ID}</Id>`), opts.officeBaseUrl || DEFAULT_OFFICE_BASE_URL) : null;
  const office = await Promise.all(p.officeWef.map(async (dir) => ({
    dir,
    installed: expectedManifest !== null && (await readOptional(join(dir, OFFICE_FILE))) === expectedManifest,
  })));
  // Windows：清单落盘不算注册完成，注册表里那条值必须正好指向这份清单。
  if (IS_WINDOWS && office.length && p.officeRegistryKey) {
    const manifestPath = join(p.officeWef[0], OFFICE_FILE);
    const reg = await readOfficeRegistryValue(p.officeRegistryKey);
    const registered = !reg?.error && reg?.exists === true && isAbsolute(String(reg.value))
      && samePath(resolve(String(reg.value)), manifestPath);
    office[0].registered = registered;
    office[0].registryKey = p.officeRegistryKey;
    if (reg?.error) office[0].registryError = reg.error;
  }
  return { certificate: cert, office, wps };
}

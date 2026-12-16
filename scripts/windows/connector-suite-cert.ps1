[CmdletBinding()]
param(
  [ValidateSet("Inspect", "Ensure", "Trust", "TrustConfirmed", "Probe")]
  [string]$Action = "Inspect",
  [Parameter(Mandatory = $true)][string]$CertDir,
  [Parameter(Mandatory = $true)][string]$SettingsPath,
  [string]$BackupRoot = "",
  [string]$RootSubject = "CN=Connector Suite DSH Local Root CA",
  [string]$LeafSubject = "CN=localhost",
  [string]$ExpectedPfxSha256 = "",
  [string]$ExpectedRootCerSha256 = "",
  [string]$ExpectedSettingsSha256 = "",
  # TrustConfirmed 专用：调用方（面板）展示给用户核验并由用户明确确认的那个根证书 SHA-1 指纹。
  # 留空表示没有确认过，脚本拒绝写根存储。
  [string]$ExpectedRootThumbprint = "",
  [string]$RunId = (Get-Date -Format "yyyyMMdd-HHmmss-fff")
)

# Connector Suite DSH 的证书脚本。
# 只操作本插件自己的根证书（Subject 带 DSH），绝不按 Subject 去删旧版证书：
# 回滚只按本次运行记录下来的指纹删。
$ErrorActionPreference = "Stop"

$pfxPath = Join-Path $CertDir "localhost.pfx"
$rootCerPath = Join-Path $CertDir "connector-suite-dsh-root-ca.cer"
$runBackupRoot = if ($BackupRoot) { Join-Path $BackupRoot $RunId } else { "" }

function Emit([object]$Value) {
  $json = $Value | ConvertTo-Json -Compress -Depth 12
  # 用 base64 输出，避免控制台代码页把中文路径或报错信息弄成乱码。
  [Console]::Out.Write([Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($json)))
}

function Get-FileSha256([string]$Path) {
  if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return "" }
  return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
}

# Create the file with a protected DACL in the same kernel operation as creation.
# Never open an existing file: in particular, do not retain its explicit ACEs.
function New-PrivateFileStream([string]$Path) {
  $sid = [System.Security.Principal.WindowsIdentity]::GetCurrent().User
  if (-not $sid) { throw "Cannot determine current Windows user SID" }
  $security = New-Object System.Security.AccessControl.FileSecurity
  $security.SetOwner($sid)
  $security.SetAccessRuleProtection($true, $false)
  $rule = New-Object System.Security.AccessControl.FileSystemAccessRule(
    $sid, [System.Security.AccessControl.FileSystemRights]::FullControl,
    [System.Security.AccessControl.AccessControlType]::Allow)
  $security.AddAccessRule($rule)
  $stream = New-Object System.IO.FileStream(
    $Path, [System.IO.FileMode]::CreateNew,
    # Write alone omits ReadPermissions/READ_CONTROL, so the handle cannot be used to read the
    # DACL back for verification; Modify also requests Synchronize for synchronous writes.
    ([System.Security.AccessControl.FileSystemRights]::Modify),
    [System.IO.FileShare]::None, 4096, [System.IO.FileOptions]::None, $security)
  try {
    # 必须用自己已经打开的句柄回读 ACL：File.GetAccessControl 会另开一次句柄，
    # 在 FileShare::None 下会撞共享冲突。FileStream.GetAccessControl 只存在于
    # .NET Framework（Windows PowerShell 5.1）；缺失时宁可失败，也不跳过 ACL 校验。
    if (-not ($stream | Get-Member -Name GetAccessControl -MemberType Method)) {
      throw "当前 PowerShell 不支持 FileStream.GetAccessControl，请使用 Windows PowerShell 5.1"
    }
    $actual = $stream.GetAccessControl()
    $rules = @($actual.GetAccessRules($true, $true, [System.Security.Principal.SecurityIdentifier]))
    if (-not $actual.AreAccessRulesProtected -or $rules.Count -ne 1 -or
        $rules[0].IdentityReference.Value -ne $sid.Value -or $rules[0].IsInherited -or
        $rules[0].AccessControlType -ne [System.Security.AccessControl.AccessControlType]::Allow -or
        (($rules[0].FileSystemRights -band [System.Security.AccessControl.FileSystemRights]::FullControl) -ne [System.Security.AccessControl.FileSystemRights]::FullControl)) {
      throw "Private file ACL verification failed for '$Path'"
    }
    return $stream
  } catch {
    $stream.Dispose()
    throw
  }
}

function Write-PrivateBytes([string]$Path, [byte[]]$Bytes) {
  $stream = New-PrivateFileStream $Path
  try { $stream.Write($Bytes, 0, $Bytes.Length); $stream.Flush() } finally { $stream.Dispose() }
}

function Copy-PrivateFile([string]$Source, [string]$Destination) {
  $inputStream = [System.IO.File]::OpenRead($Source)
  try {
    $outputStream = New-PrivateFileStream $Destination
    try { $inputStream.CopyTo($outputStream); $outputStream.Flush() } finally { $outputStream.Dispose() }
  } finally { $inputStream.Dispose() }
}

function Read-Settings {
  if (-not (Test-Path -LiteralPath $SettingsPath -PathType Leaf)) { return $null }
  try {
    $raw = [System.IO.File]::ReadAllText($SettingsPath, [System.Text.Encoding]::UTF8)
    $value = $raw | ConvertFrom-Json
    if ($null -eq $value) { return $null }
    return $value
  } catch { return $null }
}

function Get-StoreCertificates([string]$StoreName) {
  # 读证书存储一律走 .NET X509Store，不用 Get-ChildItem Cert:\。
  # 实测 Certificate provider 在刚被 Import-Module 自举进来之后，带
  # `Select-Object -First 1` 的早终止管道会假阴性：证书明明在 Root 里
  # （同一进程里 .NET 读得到、完整枚举也读得到），管道却取到 $null，
  # 于是 rootTrusted 被误判成 false、Invoke-Inspect 把已就绪的证书报成 untrusted。
  # X509Store 连续多次读取结果一致（实测 root=38 my=13 hit=1），所以读路径全部改这里。
  $store = New-Object System.Security.Cryptography.X509Certificates.X509Store -ArgumentList @($StoreName, "CurrentUser")
  $store.Open([System.Security.Cryptography.X509Certificates.OpenFlags]::ReadOnly)
  try { return @($store.Certificates) } finally { $store.Close() }
}

function Find-InStore([string]$StoreName, [string]$Thumbprint) {
  if ([string]::IsNullOrWhiteSpace($Thumbprint)) { return $null }
  $hit = @(Get-StoreCertificates $StoreName | Where-Object { $_.Thumbprint -eq $Thumbprint })
  if ($hit.Count -eq 0) { return $null }
  return $hit[0]
}

function Get-CertificateBySubject([string]$StoreName, [string]$Subject, [int]$MinimumDays) {
  $matches = @(Get-StoreCertificates $StoreName | Where-Object {
    $_.Subject -eq $Subject -and $_.HasPrivateKey -and $_.NotAfter -gt (Get-Date).AddDays($MinimumDays)
  } | Sort-Object NotAfter -Descending)
  if ($matches.Count -eq 0) { return $null }
  return $matches[0]
}

function Test-LeafUsable([object]$Certificate) {
  if (-not $Certificate) { return $false }
  if ($Certificate.Subject -ne $LeafSubject) { return $false }
  if ($Certificate.NotAfter -le (Get-Date).AddDays(1)) { return $false }
  $names = @()
  if ($Certificate.DnsNameList) { $names += @($Certificate.DnsNameList | ForEach-Object { if ($_.Unicode) { [string]$_.Unicode } else { [string]$_ } }) }
  return ($names -contains "localhost")
}

function Get-PfxCertificates([string]$Path, [string]$Passphrase) {
  $secure = ConvertTo-SecureString -String $Passphrase -AsPlainText -Force
  $data = Get-PfxData -FilePath $Path -Password $secure
  return [ordered]@{
    leaf = @($data.EndEntityCertificates) | Select-Object -First 1
    others = @($data.OtherCertificates)
  }
}

function Get-DerTlv([byte[]]$Data, [int]$Offset) {
  $tag = $Data[$Offset]
  $p = $Offset + 1
  $len = [int]$Data[$p]; $p++
  if ($len -band 0x80) {
    $n = $len -band 0x7F
    $len = 0
    for ($i = 0; $i -lt $n; $i++) { $len = ($len -shl 8) -bor [int]$Data[$p]; $p++ }
  }
  return [pscustomobject]@{
    Tag = $tag; Offset = $Offset; ContentStart = $p; ContentLen = $len; TotalLen = ($p - $Offset) + $len
  }
}

function Get-OidHex([byte[]]$Data, [object]$Tlv) {
  if ($Tlv.Tag -ne 0x06) { return "" }
  $sb = New-Object System.Text.StringBuilder
  for ($i = $Tlv.ContentStart; $i -lt ($Tlv.ContentStart + $Tlv.ContentLen); $i++) { [void]$sb.Append($Data[$i].ToString("X2")) }
  return $sb.ToString()
}

# 叶子是否真的由这张根证书签发。
# 不能只比 $leaf.Issuer -eq $root.Subject：机器上可以同时存在多张同名根证书
# （本插件重装、旧版残留、测试残留），同名判断会把"别的根签的叶子"当成自己的。
# 也不能用 X509Chain：实测机器上有同名根时，X509Chain 会把叶子按名字挂到错误的那张根上，
# 而且 ChainStatus 是空的，ChainElements 里根本不含我们真正的那张根。
# 所以这里手工拆 X.509 的 DER，用根证书公钥真验 tbsCertificate 上的签名。
function Test-IssuedBy([object]$Leaf, [object]$Root) {
  if (-not $Leaf -or -not $Root) { return $false }
  if ($Leaf.Thumbprint -eq $Root.Thumbprint) { return $false }
  if ($Leaf.Issuer -ne $Root.Subject) { return $false }
  $raw = $Leaf.RawData
  try {
    $outer = Get-DerTlv $raw 0
    if ($outer.Tag -ne 0x30) { return $false }
    $tbs = Get-DerTlv $raw $outer.ContentStart
    $sigAlg = Get-DerTlv $raw ($tbs.ContentStart + $tbs.ContentLen)
    $sig = Get-DerTlv $raw ($sigAlg.ContentStart + $sigAlg.ContentLen)
    if ($tbs.Tag -ne 0x30 -or $sigAlg.Tag -ne 0x30 -or $sig.Tag -ne 0x03) { return $false }
    $oidHex = Get-OidHex $raw (Get-DerTlv $raw $sigAlg.ContentStart)
    $hashName = switch ($oidHex) {
      "2A864886F70D01010B" { "SHA256" }
      "2A864886F70D01010C" { "SHA384" }
      "2A864886F70D01010D" { "SHA512" }
      "2A864886F70D010105" { "SHA1" }
      default { $null }
    }
    if (-not $hashName) { return $false }
    $tbsBytes = New-Object byte[] $tbs.TotalLen
    [Array]::Copy($raw, $tbs.Offset, $tbsBytes, 0, $tbs.TotalLen)
    $sigLen = $sig.ContentLen - 1
    if ($sigLen -le 0) { return $false }
    $sigBytes = New-Object byte[] $sigLen
    [Array]::Copy($raw, $sig.ContentStart + 1, $sigBytes, 0, $sigLen)
    $key = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($Root)
    if (-not $key) { return $false }
    # Windows PowerShell 5.1 上 RSACng 解析不出 VerifyData(byte[], HashAlgorithmName, RSASignaturePadding)：
    # 直接调用报 "Cannot find an overload ... argument count 3"，按基类反射也找不到该重载。
    # 走 RSACryptoServiceProvider 的 VerifyData(byte[], string, byte[]) 是实测唯一可行的路径。
    $csp = New-Object System.Security.Cryptography.RSACryptoServiceProvider
    try {
      $csp.ImportParameters($key.ExportParameters($false))
      return [bool]$csp.VerifyData($tbsBytes, $hashName, $sigBytes)
    } finally { $csp.Dispose() }
  } catch { return $false }
}

function Remove-FromCurrentUserRoot([string]$Thumbprint) {
  # Remove-Item Cert:\CurrentUser\Root\<tp> 在无人值守下会报
  # "The operation is on user root store and UI is not allowed."，
  # 实测直接删注册表键同样能让证书从 Cert:\CurrentUser\Root 消失。
  $key = "HKCU:\Software\Microsoft\SystemCertificates\Root\Certificates\{0}" -f $Thumbprint
  if (Test-Path -LiteralPath $key) { Remove-Item -LiteralPath $key -Force -ErrorAction Stop }
}

function Remove-FromCurrentUserStore([string]$StoreName, [string]$Thumbprint) {
  # 回滚也走 .NET，不依赖 Cert: provider（provider 读路径已证实会假阴性）。
  $store = New-Object System.Security.Cryptography.X509Certificates.X509Store -ArgumentList @($StoreName, "CurrentUser")
  $store.Open([System.Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite)
  try {
    $hit = @($store.Certificates | Where-Object { $_.Thumbprint -eq $Thumbprint })
    if ($hit.Count -eq 0) { return }
    foreach ($certificate in $hit) { $store.Remove($certificate) }
  } finally { $store.Close() }
}

function Add-ToCurrentUserRoot([object]$Certificate) {
  # 写入 CurrentUser\Root 只写当前用户存储，不需要管理员权限，也不自动点击任何系统弹窗（这条新路径尚未在真实 Windows 上复跑）；
  # 用系统自带的 certutil.exe，参数与证书路径全部由脚本固定给出，不调用 cmd /c 拼命令。
  # 只在调用方已核验并确认指纹后（Invoke-TrustConfirmed）或用户明确点了一键配置后才调用。
  if (-not $Certificate -or -not $Certificate.Thumbprint) { throw "缺少要写入根存储的证书" }
  if ($Certificate.Subject -ne $RootSubject) { throw "拒绝写入：证书 Subject 不是 $RootSubject" }
  if (-not (Test-Path -LiteralPath $rootCerPath -PathType Leaf)) { throw "找不到导出的根证书文件 $rootCerPath" }
  $exported = $null
  try {
    $exported = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($rootCerPath)
    if (-not [string]::Equals([string]$exported.Thumbprint, [string]$Certificate.Thumbprint, [System.StringComparison]::OrdinalIgnoreCase)) {
      throw "导出的根证书与要写入的证书指纹不一致"
    }
  } finally {
    if ($exported) { $exported.Dispose() }
  }
  $output = ""
  $exitCode = -1
  try {
    # -user 只写当前用户存储；-f 覆盖同名条目。
    $output = (& certutil.exe -user -addstore -f Root $rootCerPath 2>&1 | Out-String)
    $exitCode = $LASTEXITCODE
  } catch {
    throw "调用 certutil 失败：$($_.Exception.Message)"
  }
  if ($exitCode -ne 0) {
    throw ("certutil 写入 CurrentUser\Root 失败（退出码 {0}）：{1}" -f $exitCode, ($output -replace '\s+', ' ').Trim())
  }
  # 不采信命令自己的退出码：写完必须用 .NET 读回根存储确认。
  if (-not (Find-InStore "Root" $Certificate.Thumbprint)) { throw "写入后 CurrentUser\Root 里仍找不到该根证书" }
}

function Invoke-Inspect {
  $settings = Read-Settings
  if (-not $settings -or -not (Test-Path -LiteralPath $pfxPath -PathType Leaf) -or -not (Test-Path -LiteralPath $rootCerPath -PathType Leaf)) {
    return [ordered]@{ state = "missing"; reason = "" }
  }
  $passphrase = [string]$settings.pfxPassphrase
  if ([string]::IsNullOrWhiteSpace($passphrase)) { return [ordered]@{ state = "invalid"; reason = "certificate-settings.json 缺少 pfxPassphrase" } }
  try {
    $bundle = Get-PfxCertificates $pfxPath $passphrase
  } catch {
    return [ordered]@{ state = "invalid"; reason = "无法读取 localhost.pfx：$($_.Exception.Message)" }
  }
  $leaf = $bundle.leaf
  if (-not $leaf) { return [ordered]@{ state = "invalid"; reason = "localhost.pfx 里没有终端证书" } }
  if ($leaf.Subject -ne $LeafSubject) { return [ordered]@{ state = "invalid"; reason = "叶子证书 Subject 不是 $LeafSubject" } }
  if ($settings.leafThumbprint -and $leaf.Thumbprint -ne [string]$settings.leafThumbprint) {
    return [ordered]@{ state = "invalid"; reason = "叶子证书指纹与 certificate-settings.json 不一致" }
  }
  if (-not (Test-LeafUsable $leaf)) { return [ordered]@{ state = "invalid"; reason = "叶子证书缺少 localhost SAN 或已过期" } }
  $rootThumbprint = [string]$settings.rootThumbprint
  if ([string]::IsNullOrWhiteSpace($rootThumbprint)) { return [ordered]@{ state = "invalid"; reason = "certificate-settings.json 缺少 rootThumbprint" } }
  try {
    $exportedRoot = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($rootCerPath)
    try {
      if ($exportedRoot.Thumbprint -ne $rootThumbprint) {
        return [ordered]@{ state = "invalid"; reason = "导出的根证书指纹与 certificate-settings.json 不一致" }
      }
    } finally { $exportedRoot.Dispose() }
  } catch {
    return [ordered]@{ state = "invalid"; reason = "无法读取导出的根证书：$($_.Exception.Message)" }
  }
  $root = @($bundle.others) | Where-Object { $_.Thumbprint -eq $rootThumbprint } | Select-Object -First 1
  if (-not $root) { return [ordered]@{ state = "invalid"; reason = "localhost.pfx 不含记录的根证书，证书链不完整" } }
  if ($root.Subject -ne $RootSubject) { return [ordered]@{ state = "invalid"; reason = "根证书 Subject 不是 $RootSubject" } }
  if (-not (Test-IssuedBy $leaf $root)) { return [ordered]@{ state = "invalid"; reason = "叶子证书不是由本插件根证书签发的" } }
  if ($root.NotAfter -le (Get-Date).AddDays(1)) { return [ordered]@{ state = "invalid"; reason = "根证书已过期或 24 小时内过期" } }

  $trusted = Find-InStore "Root" $rootThumbprint
  if ($trusted) {
    return [ordered]@{ state = "ready"; reason = ""; rootThumbprint = $rootThumbprint; leafThumbprint = $leaf.Thumbprint }
  }
  return [ordered]@{ state = "untrusted"; reason = "系统尚未信任该根证书"; rootThumbprint = $rootThumbprint; leafThumbprint = $leaf.Thumbprint }
}

function Invoke-Trust {
  $settings = Read-Settings
  if (-not $settings) { return [ordered]@{ ok = $false; method = $null; reason = "certificate-settings.json 不存在"; needsAdmin = $false } }
  $rootThumbprint = [string]$settings.rootThumbprint
  if ([string]::IsNullOrWhiteSpace($rootThumbprint)) { return [ordered]@{ ok = $false; method = $null; reason = "certificate-settings.json 缺少 rootThumbprint"; needsAdmin = $false } }
  $root = Find-InStore "My" $rootThumbprint
  if (-not $root) { return [ordered]@{ ok = $false; method = $null; reason = "CurrentUser\My 里找不到本插件根证书"; needsAdmin = $false } }
  $already = Find-InStore "Root" $rootThumbprint
  if ($already) { return [ordered]@{ ok = $true; method = "current-user-root"; reason = ""; needsAdmin = $false; alreadyTrusted = $true; rootThumbprint = $rootThumbprint } }
  try {
    Add-ToCurrentUserRoot $root
  } catch {
    return [ordered]@{
      ok = $false
      method = $null
      reason = $_.Exception.Message
      needsAdmin = $false
      needsManual = $true
    }
  }
  return [ordered]@{ ok = $true; method = "current-user-root"; reason = ""; needsAdmin = $false; alreadyTrusted = $false; rootThumbprint = $rootThumbprint }
}

# 用户已经在界面上核验过指纹并明确确认之后，才由这里把根证书写进 CurrentUser\Root。
# 与 Invoke-Trust 的区别：这个动作要求调用方把"用户确认的那个指纹"原样传进来，脚本逐项比对一致才动手。
# 只写当前用户根存储，不需要管理员权限；实际写入复用 Add-ToCurrentUserRoot（内置 certutil，路径与参数由本脚本给出）。
function Invoke-TrustConfirmed {
  $fail = {
    param([string]$Reason)
    return [ordered]@{ ok = $false; method = $null; reason = $Reason; needsAdmin = $false; needsManual = $true }
  }
  $settings = Read-Settings
  if (-not $settings) { return & $fail "certificate-settings.json 不存在" }
  $rootThumbprint = [string]$settings.rootThumbprint
  if ([string]::IsNullOrWhiteSpace($rootThumbprint)) { return & $fail "certificate-settings.json 缺少 rootThumbprint" }
  $confirmed = ([string]$ExpectedRootThumbprint).Trim()
  if ([string]::IsNullOrWhiteSpace($confirmed)) { return & $fail "未提供用户确认的根证书指纹，拒绝写入系统根存储" }
  if (-not [string]::Equals($confirmed, $rootThumbprint, [System.StringComparison]::OrdinalIgnoreCase)) {
    return & $fail "确认的指纹与 certificate-settings.json 记录的根证书指纹不一致"
  }
  if (-not (Test-Path -LiteralPath $rootCerPath -PathType Leaf)) { return & $fail "找不到导出的根证书文件 $rootCerPath" }
  $exported = $null
  try {
    $exported = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($rootCerPath)
    if ($exported.Thumbprint -ne $rootThumbprint) { return & $fail "导出的根证书指纹与记录不一致" }
    if ($exported.Subject -ne $RootSubject) { return & $fail "导出的根证书 Subject 不是 $RootSubject" }
    if ($exported.NotAfter -le (Get-Date)) { return & $fail "根证书已过期" }
  } catch {
    return & $fail "无法读取导出的根证书：$($_.Exception.Message)"
  } finally {
    if ($exported) { $exported.Dispose() }
  }
  $root = Find-InStore "My" $rootThumbprint
  if (-not $root) { return & $fail "CurrentUser\My 里找不到本插件根证书" }
  if (Find-InStore "Root" $rootThumbprint) {
    return [ordered]@{ ok = $true; method = "current-user-root"; reason = ""; needsAdmin = $false; alreadyTrusted = $true; rootThumbprint = $rootThumbprint }
  }
  try {
    Add-ToCurrentUserRoot $root
  } catch {
    return & $fail $_.Exception.Message
  }
  return [ordered]@{ ok = $true; method = "current-user-root"; reason = ""; needsAdmin = $false; alreadyTrusted = $false; rootThumbprint = $rootThumbprint }
}

function Initialize-CertificateProvider {
  # Cert: 驱动器由 Microsoft.PowerShell.Security 模块的 Certificate provider 提供。
  # 当 PSModulePath 里缺 $PSHOME\Modules（例如被 pwsh 7 的目录覆盖）时，New-SelfSignedCertificate
  # 这些 cmdlet 还在，但 provider 没注册，于是报 "Cannot find drive. A drive with the name 'Cert'
  # does not exist."——很容易误判成证书功能缺失。这里把系统模块目录补回 PSModulePath 并按全路径
  # 导入该模块；只导入 PKI 无效（实测）。
  if (Get-PSDrive -Name Cert -ErrorAction SilentlyContinue) { return }

  $candidates = @()
  if ($env:SystemRoot) { $candidates += (Join-Path $env:SystemRoot "System32\WindowsPowerShell\v1.0\Modules") }
  if ($PSHOME) { $candidates += (Join-Path $PSHOME "Modules") }
  foreach ($dir in $candidates) {
    if (-not (Test-Path -LiteralPath $dir)) { continue }
    if (($env:PSModulePath -split ";") -contains $dir) { continue }
    $env:PSModulePath = "$dir;$env:PSModulePath"
  }

  try { Import-Module -Name "Microsoft.PowerShell.Security" -ErrorAction Stop } catch { }
  if (Get-PSDrive -Name Cert -ErrorAction SilentlyContinue) { return }

  foreach ($dir in $candidates) {
    $manifest = Join-Path $dir "Microsoft.PowerShell.Security\Microsoft.PowerShell.Security.psd1"
    if (-not (Test-Path -LiteralPath $manifest)) { continue }
    try { Import-Module -Name $manifest -ErrorAction Stop } catch { }
    if (Get-PSDrive -Name Cert -ErrorAction SilentlyContinue) { return }
  }

  throw "Cert: 驱动器不可用：PSModulePath 缺少系统模块目录（$($env:PSModulePath)），且无法导入 Microsoft.PowerShell.Security"
}

$operation = $Action
$createdCertificates = @()
$fileBackups = [ordered]@{}
$temporaryFiles = @()

try {
  Initialize-CertificateProvider

  if ($Action -eq "Probe") {
    # 只验证 Certificate provider 可用，不创建、不删除任何证书，也不读任何文件。
    # 供回归测试钉住"PSModulePath 不全也能跑"，不参与业务流程。
    # certDrive 必须真的问一次驱动器：New-SelfSignedCertificate / Export-Certificate 仍然需要
    # Certificate provider（读存储已改走 .NET X509Store），所以这里不能写死 true。
    $certDrive = [bool](Get-PSDrive -Name Cert -ErrorAction SilentlyContinue)
    $count = (Get-StoreCertificates "My").Count
    Emit ([ordered]@{ ok = $true; certDrive = $certDrive; myCount = $count })
    exit 0
  }

  if ($Action -eq "Inspect") {
    Emit (Invoke-Inspect)
    exit 0
  }
  if ($Action -eq "Trust") {
    Emit (Invoke-Trust)
    exit 0
  }
  if ($Action -eq "TrustConfirmed") {
    Emit (Invoke-TrustConfirmed)
    exit 0
  }

  # ── Ensure ──
  if ($ExpectedPfxSha256 -and ((Get-FileSha256 $pfxPath) -ne $ExpectedPfxSha256)) { throw "localhost.pfx 在配置期间已变化" }
  if ($ExpectedRootCerSha256 -and ((Get-FileSha256 $rootCerPath) -ne $ExpectedRootCerSha256)) { throw "connector-suite-dsh-root-ca.cer 在配置期间已变化" }
  if ($ExpectedSettingsSha256 -and ((Get-FileSha256 $SettingsPath) -ne $ExpectedSettingsSha256)) { throw "certificate-settings.json 在配置期间已变化" }

  New-Item -ItemType Directory -Path $CertDir -Force | Out-Null
  $settingsParent = Split-Path -Parent ([System.IO.Path]::GetFullPath($SettingsPath))
  if ($settingsParent) { New-Item -ItemType Directory -Path $settingsParent -Force | Out-Null }
  if (-not $runBackupRoot) { throw "BackupRoot 不能为空" }
  New-Item -ItemType Directory -Path $runBackupRoot -Force | Out-Null

  foreach ($pair in @(@("pfx", $pfxPath), @("rootCer", $rootCerPath), @("settings", $SettingsPath))) {
    $name = [string]$pair[0]
    $path = [string]$pair[1]
    $existed = Test-Path -LiteralPath $path -PathType Leaf
    $backupPath = ""
    if ($existed) {
      $backupPath = Join-Path $runBackupRoot ("{0}-{1}" -f $name, (Split-Path -Leaf $path))
      Copy-PrivateFile $path $backupPath
    }
    $fileBackups[$name] = [ordered]@{ path = $path; existed = $existed; backupPath = $backupPath; touched = $false }
  }

  $settings = Read-Settings
  $passphrase = if ($settings -and $settings.pfxPassphrase) { [string]$settings.pfxPassphrase } else { "" }
  if ([string]::IsNullOrWhiteSpace($passphrase)) {
    $bytes = New-Object byte[] 32
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try { $rng.GetBytes($bytes) } finally { $rng.Dispose() }
    $passphrase = [Convert]::ToBase64String($bytes)
  }

  $operation = "locate root certificate"
  $root = $null
  if ($settings -and $settings.rootThumbprint) {
    $candidate = Find-InStore "My" ([string]$settings.rootThumbprint)
    if ($candidate -and $candidate.HasPrivateKey -and $candidate.NotAfter -gt (Get-Date).AddDays(60)) { $root = $candidate }
  }
  if (-not $root) { $root = Get-CertificateBySubject "My" $RootSubject 60 }
  if (-not $root) {
    $operation = "create root certificate"
    $root = New-SelfSignedCertificate `
      -Type Custom `
      -Subject $RootSubject `
      -KeyAlgorithm RSA `
      -KeyLength 3072 `
      -HashAlgorithm SHA256 `
      -KeyExportPolicy Exportable `
      -KeyUsage @("CertSign", "CRLSign", "DigitalSignature") `
      -CertStoreLocation "Cert:\CurrentUser\My" `
      -NotAfter (Get-Date).AddYears(10) `
      -TextExtension @("2.5.29.19={critical}{text}ca=1&pathlength=0")
    $createdCertificates += [ordered]@{ store = "My"; thumbprint = $root.Thumbprint; subject = $root.Subject }
  }

  $operation = "trust root certificate"
  $trustedRoot = Find-InStore "Root" $root.Thumbprint
  $trustError = ""
  if (-not $trustedRoot) {
    try {
      Add-ToCurrentUserRoot $root
      $createdCertificates += [ordered]@{ store = "Root"; thumbprint = $root.Thumbprint; subject = $root.Subject }
    } catch {
      # 信任失败不该把已经生成好的证书材料一起回滚掉：
      # 留材料、报 untrusted，让上层提示用户核验指纹后在面板点「确认信任」。
      $trustError = $_.Exception.Message
    }
  }

  $operation = "locate localhost certificate"
  # 不能只按 Subject 取第一张就完事：机器上可能有多张 CN=localhost（历史根签的、别的根签的）。
  # 必须取"真的由本次选中的根签发"的那张，否则导出的 PFX 里链的是另一张根。
  $leaf = $null
  foreach ($candidate in @(Get-StoreCertificates "My" | Where-Object {
      $_.Subject -eq $LeafSubject -and $_.HasPrivateKey -and $_.NotAfter -gt (Get-Date).AddDays(30)
    } | Sort-Object NotAfter -Descending)) {
    # 不能写成 `if (Test-LeafUsable $candidate -and (Test-IssuedBy ...))`：
    # PowerShell 把命令调用放在参数位置时，-and 会被当成前一个命令的实参吞掉
    # （实测 Test-Show 'x' -and (Test-B 'x' 'y') → positional=2 args=[-and,False]），
    # 于是 Test-IssuedBy 根本不会被调用，if 只剩 Test-LeafUsable 的结果，
    # 别的根签发的 CN=localhost 会被当成本插件的叶子选中。必须先落到变量里再判断。
    $candidateUsable = Test-LeafUsable $candidate
    $candidateIssuedByRoot = $false
    if ($candidateUsable) { $candidateIssuedByRoot = Test-IssuedBy $candidate $root }
    if ($candidateUsable -and $candidateIssuedByRoot) { $leaf = $candidate; break }
  }
  if (-not (Test-LeafUsable $leaf)) {
    $operation = "create localhost certificate"
    $leaf = New-SelfSignedCertificate `
      -Type Custom `
      -Subject $LeafSubject `
      -DnsName @("localhost") `
      -Signer $root `
      -KeyAlgorithm RSA `
      -KeyLength 2048 `
      -HashAlgorithm SHA256 `
      -KeyExportPolicy Exportable `
      -KeyUsage @("DigitalSignature", "KeyEncipherment") `
      -CertStoreLocation "Cert:\CurrentUser\My" `
      -NotAfter (Get-Date).AddYears(3) `
      -TextExtension @(
        "2.5.29.19={critical}{text}ca=0",
        "2.5.29.37={text}1.3.6.1.5.5.7.3.1"
      )
    $createdCertificates += [ordered]@{ store = "My"; thumbprint = $leaf.Thumbprint; subject = $leaf.Subject }
  }

  $operation = "export localhost PFX"
  $securePassphrase = ConvertTo-SecureString -String $passphrase -AsPlainText -Force
  $pfxTemp = Join-Path $CertDir ("connector-suite-dsh-{0}-{1}.pfx.tmp" -f $RunId, [guid]::NewGuid().ToString("N"))
  $temporaryFiles += $pfxTemp
  # 不用 Export-PfxCertificate -ChainOption BuildChain：它按 Subject 名字去系统证书库里找上级，
  # 机器上同时存在多张同名根证书（重装残留、旧版残留、测试残留）时，会把叶子链到别的那张根上，
  # 导出不含本插件根指纹的 PFX。这里自己组 collection：叶子带私钥 + 显式指定的根公钥，
  # 链完全由我们决定，不依赖系统的按名匹配。
  $pfxCollection = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2Collection
  $pfxCollection.Add($leaf) | Out-Null
  $pfxCollection.Add((New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(, $root.RawData))) | Out-Null
  Write-PrivateBytes $pfxTemp ($pfxCollection.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pkcs12, $passphrase))
  $null = Get-PfxData -FilePath $pfxTemp -Password $securePassphrase

  $operation = "replace localhost.pfx"
  if (Test-Path -LiteralPath $pfxPath) { Remove-Item -LiteralPath $pfxPath -Force }
  $fileBackups["pfx"].touched = $true
  Move-Item -LiteralPath $pfxTemp -Destination $pfxPath

  $operation = "export root certificate"
  $cerTemp = Join-Path $CertDir ("connector-suite-dsh-{0}-{1}.cer.tmp" -f $RunId, [guid]::NewGuid().ToString("N"))
  $temporaryFiles += $cerTemp
  $cerBytes = $root.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert)
  Write-PrivateBytes $cerTemp $cerBytes
  if (Test-Path -LiteralPath $rootCerPath) { Remove-Item -LiteralPath $rootCerPath -Force }
  $fileBackups["rootCer"].touched = $true
  Move-Item -LiteralPath $cerTemp -Destination $rootCerPath

  $operation = "write certificate settings"
  $settingsTemp = Join-Path $settingsParent ("connector-suite-dsh-{0}-{1}.json.tmp" -f $RunId, [guid]::NewGuid().ToString("N"))
  $temporaryFiles += $settingsTemp
  $payload = [ordered]@{
    pfxPath = $pfxPath
    pfxPassphrase = $passphrase
    rootThumbprint = $root.Thumbprint
    leafThumbprint = $leaf.Thumbprint
    rootSubject = $RootSubject
    leafSubject = $LeafSubject
  }
  Write-PrivateBytes $settingsTemp ([System.Text.Encoding]::UTF8.GetBytes((($payload | ConvertTo-Json -Depth 6) + "`n")))
  if (Test-Path -LiteralPath $SettingsPath) { Remove-Item -LiteralPath $SettingsPath -Force }
  $fileBackups["settings"].touched = $true
  Move-Item -LiteralPath $settingsTemp -Destination $SettingsPath

  $operation = "verify result"
  $verified = Invoke-Inspect
  if ($verified.state -eq "invalid" -or $verified.state -eq "missing") {
    throw "生成后校验未通过：$($verified.state) $($verified.reason)"
  }

  Emit ([ordered]@{
    ok = $true
    generated = (@($createdCertificates).Count -gt 0)
    state = $verified.state
    reason = $verified.reason
    trustError = $trustError
    backupDir = $runBackupRoot
    pfxPath = $pfxPath
    rootCerPath = $rootCerPath
    settingsPath = $SettingsPath
    rootThumbprint = $root.Thumbprint
    leafThumbprint = $leaf.Thumbprint
    createdCertificates = @($createdCertificates)
  })
  exit 0
} catch {
  $originalError = $_.Exception.Message
  $cleanupErrors = @()
  try {
    foreach ($temporary in @($temporaryFiles)) {
      if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force -ErrorAction SilentlyContinue }
    }
    # 只删本次运行新建的证书条目（按指纹），绝不按 Subject 匹配删除旧版证书。
    foreach ($certificate in @($createdCertificates)) {
      try {
        if ([string]$certificate.store -eq "Root") {
          Remove-FromCurrentUserRoot ([string]$certificate.thumbprint)
        } else {
          Remove-FromCurrentUserStore ([string]$certificate.store) ([string]$certificate.thumbprint)
        }
      } catch {
        $cleanupErrors += "certificate '$($certificate.store)\$($certificate.thumbprint)': $($_.Exception.Message)"
      }
    }
    foreach ($name in @("settings", "rootCer", "pfx")) {
      $info = $fileBackups[$name]
      if (-not $info -or -not $info.touched) { continue }
      try {
        if ($info.existed) {
          if (Test-Path -LiteralPath $info.path) { Remove-Item -LiteralPath $info.path -Force -ErrorAction SilentlyContinue }
          # Rollback writes under a fresh private DACL too; an unsafe original ACL
          # must not be reintroduced to sensitive content.
          Copy-PrivateFile $info.backupPath $info.path
        } elseif (Test-Path -LiteralPath $info.path) {
          Remove-Item -LiteralPath $info.path -Force -ErrorAction SilentlyContinue
        }
      } catch {
        $cleanupErrors += "file '$name': $($_.Exception.Message)"
      }
    }
  } catch {
    $cleanupErrors += $_.Exception.Message
  }
  $cleanupStatus = if ($cleanupErrors.Count -eq 0) { "restored" } else { "failed" }
  Emit ([ordered]@{
    ok = $false
    state = "error"
    operation = $operation
    reason = $originalError
    backupDir = $runBackupRoot
    cleanupStatus = $cleanupStatus
    cleanupErrors = @($cleanupErrors)
    createdCertificates = @($createdCertificates)
  })
  exit 0
}

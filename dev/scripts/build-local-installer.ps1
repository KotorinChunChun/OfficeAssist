param(
    [Parameter(Mandatory)][string]$Payload,
    [Parameter(Mandatory)][string]$OutputDirectory,
    [Parameter(Mandatory)][string]$Compiler
)
$ErrorActionPreference = 'Stop'

$payloadPath = (Resolve-Path -LiteralPath $Payload).Path
$compilerPath = (Resolve-Path -LiteralPath $Compiler).Path
$outputPath = [IO.Path]::GetFullPath($OutputDirectory)
$payloadPrefix = $payloadPath.TrimEnd('\', '/') + [IO.Path]::DirectorySeparatorChar
if ($outputPath.Equals($payloadPath, [StringComparison]::OrdinalIgnoreCase) -or
    $outputPath.StartsWith($payloadPrefix, [StringComparison]::OrdinalIgnoreCase)) {
    throw '出力先は配布入力フォルダーの外に指定してください。'
}

$definition = Get-Content -LiteralPath (Join-Path $payloadPath 'tool.json') -Raw | ConvertFrom-Json
$version = $definition.version
$numeric = $null
if ($definition.schemaVersion -ne 1 -or $definition.id -cne 'office-assist' -or
    $definition.name -cne 'OfficeAssist' -or $definition.appId -cne 'KotorinToys.OfficeAssist' -or
    $definition.installedExecutable -cne 'OfficeAssist.exe' -or $version -isnot [string] -or
    $version -cnotmatch '\A(?:0|[1-9][0-9]*)(?:\.(?:0|[1-9][0-9]*)){2,3}\z' -or
    -not [version]::TryParse($version, [ref]$numeric) -or $numeric.Revision -eq 0 -or
    @($numeric.Major, $numeric.Minor, $numeric.Build, $numeric.Revision).Where({ $_ -gt 65535 }).Count) {
    throw 'OfficeAssistの製品定義または版番号が不正です。'
}

$exe = Get-Item -LiteralPath (Join-Path $payloadPath 'OfficeAssist.exe')
$info = $exe.VersionInfo
$fileVersion = [version]::new($info.FileMajorPart, $info.FileMinorPart, $info.FileBuildPart, $info.FilePrivatePart)
$fieldCount = if ($fileVersion.Revision -gt 0) { 4 } else { 3 }
$fileVersionText = $fileVersion.ToString($fieldCount)
if ($info.ProductName -cne $definition.name -or $fileVersionText -cne $version -or
    ($info.ProductVersion -split '\+', 2)[0] -cne $version) {
    throw 'OfficeAssist.exeの製品名または版がtool.jsonと一致しません。'
}

$setupName = "OfficeAssist-$version-setup.exe"
$setupPath = Join-Path $outputPath $setupName
$catalogPath = Join-Path $outputPath 'packages.json'
if ((Test-Path -LiteralPath $outputPath) -and @(Get-ChildItem -LiteralPath $outputPath -Force).Count -gt 0) {
    throw '空の出力フォルダーを指定してください。'
}
New-Item -ItemType Directory -Path $outputPath -Force | Out-Null
$script = Join-Path $PSScriptRoot '../../packaging/office-assist-local.iss'
& $compilerPath "/DPayload=$payloadPath" "/DOutputDirectory=$outputPath" "/DProductVersion=$version" $script
if ($LASTEXITCODE -ne 0) { throw 'OfficeAssistのセットアップを作成できませんでした。' }

$setupInfo = (Get-Item -LiteralPath $setupPath).VersionInfo
$setupVersion = [version]::new($setupInfo.FileMajorPart, $setupInfo.FileMinorPart, $setupInfo.FileBuildPart, $setupInfo.FilePrivatePart)
if ($setupVersion -ne $fileVersion -or $setupInfo.ProductVersion.Trim() -cne $version) {
    throw 'セットアップの版がOfficeAssist.exeと一致しません。'
}

$catalog = [ordered]@{
    schemaVersion = 1
    distributionStatus = 'unpublished'
    packages = @([ordered]@{
        id = $definition.id
        name = $definition.name
        version = $version
        appId = $definition.appId
        file = $setupName
        sha256 = (Get-FileHash -LiteralPath $setupPath -Algorithm SHA256).Hash.ToLowerInvariant()
        signature = 'unsigned-local-build'
    })
}
$catalog | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $catalogPath -Encoding utf8
Write-Output $catalogPath

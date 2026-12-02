<#
.SYNOPSIS
  xdocdiff-git を TortoiseGit の拡張子別差分ツールとして登録／解除します。

.DESCRIPTION
  HKCU\Software\TortoiseGit\DiffTools\<拡張子> に
    "<ExePath>" %base %mine %bname %yname
  を書き込みます（TortoiseGit の「設定 → 差分ビューア → 詳細...」と同じ場所）。
  登録前の値は HKCU\Software\xdocdiff-git\DiffToolsBackup に保存し、-Uninstall で元に戻します。
  現在のユーザーの設定だけを変更するので、管理者権限は不要です。

.EXAMPLE
  .\register-tortoisegit.ps1
  .\register-tortoisegit.ps1 -ExePath 'D:\tools\xdocdiff\xdocdiff-git.exe' -Extensions .docx,.xlsx,.pptx
  .\register-tortoisegit.ps1 -Uninstall
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string]$ExePath = (Join-Path $env:ProgramFiles 'xdocdiff-git\xdocdiff-git.exe'),

    [string[]]$Extensions = @(
        '.doc', '.docx', '.docm', '.xls', '.xlsx', '.xlsm', '.ppt', '.pptx', '.pptm',
        '.pdf', '.rtf',
        '.sxw', '.sxc', '.sxi', '.sxd', '.odt', '.ods', '.odp', '.odg',
        '.jaw', '.jtw', '.jbw', '.juw', '.jfw', '.jvw', '.jtd', '.jtt',
        '.oas', '.oa2', '.oa3', '.bun', '.wj2', '.wj3', '.wk3', '.wk4', '.123', '.wri',
        '.mht', '.eml'
    ),

    [switch]$Uninstall
)

$ErrorActionPreference = 'Stop'
$diffToolsKey = 'HKCU:\Software\TortoiseGit\DiffTools'
$backupKey    = 'HKCU:\Software\xdocdiff-git\DiffToolsBackup'
$noValue      = '<none>'    # 登録前に値がなかったことを示す印

function Get-RegValue([string]$Key, [string]$Name) {
    $item = Get-ItemProperty -Path $Key -Name $Name -ErrorAction SilentlyContinue
    if ($null -eq $item) { return $null }
    return $item.$Name
}

# powershell -File 経由では ".docx,.xlsx" が 1 つの文字列で渡されるため、区切り文字でも分割する
$Extensions = $Extensions | ForEach-Object { $_ -split '[,;\s]+' } | Where-Object { $_ } |
    ForEach-Object { $e = $_.Trim().ToLower(); if (-not $e.StartsWith('.')) { $e = ".$e" }; $e }

if ($Uninstall) {
    if (-not (Test-Path $backupKey)) {
        Write-Host 'バックアップが見つかりません。登録されていないようです。'
        return
    }
    foreach ($ext in $Extensions) {
        $old = Get-RegValue $backupKey $ext
        if ($null -eq $old) { continue }

        if ($PSCmdlet.ShouldProcess("$diffToolsKey\$ext", '元に戻す')) {
            if ($old -eq $noValue) {
                Remove-ItemProperty -Path $diffToolsKey -Name $ext -ErrorAction SilentlyContinue
                Write-Host "$ext : 削除しました"
            } else {
                Set-ItemProperty -Path $diffToolsKey -Name $ext -Value $old
                Write-Host "$ext : 元に戻しました -> $old"
            }
            Remove-ItemProperty -Path $backupKey -Name $ext
        }
    }
    if (-not (Get-Item $backupKey).Property) { Remove-Item -Path 'HKCU:\Software\xdocdiff-git' -Recurse }
    return
}

if (-not (Test-Path -LiteralPath $ExePath)) {
    throw "xdocdiff-git.exe が見つかりません: $ExePath`n-ExePath でインストール先を指定してください。"
}
$ExePath = (Resolve-Path -LiteralPath $ExePath).Path
$command = "`"$ExePath`" %base %mine %bname %yname"

if (-not (Test-Path $diffToolsKey)) { New-Item -Path $diffToolsKey -Force | Out-Null }
if (-not (Test-Path $backupKey))    { New-Item -Path $backupKey -Force | Out-Null }

foreach ($ext in $Extensions) {
    $current = Get-RegValue $diffToolsKey $ext
    if ($current -eq $command) { Write-Host "$ext : 登録済み"; continue }

    if ($PSCmdlet.ShouldProcess("$diffToolsKey\$ext", "設定: $command")) {
        # 初回登録時だけ元の値を保存する（再実行で上書きしない）
        if ($null -eq (Get-RegValue $backupKey $ext)) {
            $backup = if ($null -eq $current) { $noValue } else { $current }
            Set-ItemProperty -Path $backupKey -Name $ext -Value $backup
        }
        Set-ItemProperty -Path $diffToolsKey -Name $ext -Value $command
        Write-Host "$ext : 登録しました"
    }
}
Write-Host ''
Write-Host "差分ツール: $command"

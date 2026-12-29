[CmdletBinding()]
param(
    [string]$Executavel=(Join-Path $PSScriptRoot 'compilacao\SistemaEstoqueVendas.exe'),
    [string]$Destino=(Join-Path $env:LOCALAPPDATA 'Programas\SEV\1.3'),
    [string]$PastaAtalho=[Environment]::GetFolderPath('DesktopDirectory')
)
$ErrorActionPreference='Stop'
if (!(Test-Path -LiteralPath $Executavel -PathType Leaf)) { throw 'Compile o executavel 1.3 primeiro.' }
$registro=[Microsoft.Win32.RegistryKey]::OpenBaseKey('ClassesRoot','Registry32')
try {
    foreach ($classe in 'MSOLEDBSQL19','ADODB.Connection') {
        if (!$registro.OpenSubKey("$classe\CLSID")) { throw "Componente de 32 bits ausente: $classe" }
    }
} finally { $registro.Dispose() }
$destinoExe=Join-Path $Destino 'SistemaEstoqueVendas.exe'
$atalho=Join-Path $PastaAtalho 'SEV 1.3.lnk'
if (!(Test-Path -LiteralPath $PastaAtalho -PathType Container)) { throw 'Pasta do atalho ausente.' }
if ((Test-Path -LiteralPath $destinoExe) -or (Test-Path -LiteralPath $atalho)) {
    throw 'Instalacao ou atalho existente. Preserve a versao anterior e confira os caminhos.'
}
[void](New-Item -Path $Destino -ItemType Directory -Force)
Copy-Item -LiteralPath $Executavel -Destination $destinoExe
$config=Join-Path $Destino 'sev.ini'
if (!(Test-Path -LiteralPath $config)) {
    $origem=Join-Path (Split-Path -Parent $Executavel) 'sev.ini'
    if (!(Test-Path -LiteralPath $origem)) { $origem=Join-Path $PSScriptRoot 'sev.exemplo.ini' }
    Copy-Item -LiteralPath $origem -Destination $config
}
$shell=New-Object -ComObject WScript.Shell
$link=$shell.CreateShortcut($atalho)
$link.TargetPath=$destinoExe
$link.WorkingDirectory=$Destino
$link.IconLocation="$destinoExe,0"
$link.Save()
Write-Output "Confira $config antes de abrir o SEV. Banco e dependencias permanecem inalterados."

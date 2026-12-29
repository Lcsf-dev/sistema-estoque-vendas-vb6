[CmdletBinding()]
param(
    [string]$Executavel = (Join-Path $PSScriptRoot 'compilacao\SistemaEstoqueVendas.exe'),
    [string]$Destino = (Join-Path $env:LOCALAPPDATA 'Programas\SEV\1.3'),
    [string]$PastaAtalho = [Environment]::GetFolderPath('DesktopDirectory')
)

$ErrorActionPreference = 'Stop'
if (!(Test-Path -LiteralPath $Executavel -PathType Leaf)) {
    throw 'Compile o executável 1.3 primeiro.'
}
$registro = [Microsoft.Win32.RegistryKey]::OpenBaseKey('ClassesRoot', 'Registry32')

try {
    foreach ($classe in 'MSOLEDBSQL19', 'ADODB.Connection') {
        if (!$registro.OpenSubKey("$classe\CLSID")) {
            throw "Componente de 32 bits ausente: $classe"
        }
    }
} finally {
    $registro.Dispose()
}
$executavelDestino = Join-Path $Destino 'SistemaEstoqueVendas.exe'
$atalho = Join-Path $PastaAtalho 'SEV 1.3.lnk'
if (!(Test-Path -LiteralPath $PastaAtalho -PathType Container)) {
    throw 'Pasta do atalho ausente.'
}
if ((Test-Path -LiteralPath $executavelDestino) -or (Test-Path -LiteralPath $atalho)) {
    throw 'Instalação ou atalho existente. Preserve a versão anterior e confira os caminhos.'
}
[void](New-Item -Path $Destino -ItemType Directory -Force)
Copy-Item -LiteralPath $Executavel -Destination $executavelDestino
$configuracao = Join-Path $Destino 'sev.ini'
if (!(Test-Path -LiteralPath $configuracao)) {
    $origem = Join-Path (Split-Path -Parent $Executavel) 'sev.ini'
    if (!(Test-Path -LiteralPath $origem)) {
        $origem = Join-Path $PSScriptRoot 'sev.exemplo.ini'
    }
    Copy-Item -LiteralPath $origem -Destination $configuracao
}
$ambienteWindows = New-Object -ComObject WScript.Shell
$atalhoWindows = $ambienteWindows.CreateShortcut($atalho)
$atalhoWindows.TargetPath = $executavelDestino
$atalhoWindows.WorkingDirectory = $Destino
$atalhoWindows.IconLocation = "$executavelDestino,0"
$atalhoWindows.Save()
Write-Output "Confira $configuracao antes de abrir o SEV. Banco e dependências permanecem inalterados."

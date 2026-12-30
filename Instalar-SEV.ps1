# Instala o cliente e o atalho sem configurar o servidor SQL nem registrar dependências.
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
# O executável VB6 usa componentes COM de 32 bits mesmo no Windows de 64 bits.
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
# A verificação dos dois destinos antes da cópia protege a instalação e o atalho anteriores.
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
# Preserva as opções locais. Na primeira configuração, prefere o INI distribuído com o executável.
$configuracao = Join-Path $Destino 'sev.ini'
if (!(Test-Path -LiteralPath $configuracao)) {
    $origem = Join-Path (Split-Path -Parent $Executavel) 'sev.ini'
    if (!(Test-Path -LiteralPath $origem)) {
        $origem = Join-Path $PSScriptRoot 'sev.exemplo.ini'
    }
    Copy-Item -LiteralPath $origem -Destination $configuracao
}
# O diretório de trabalho do atalho mantém os caminhos relativos na pasta da instalação.
$ambienteWindows = New-Object -ComObject WScript.Shell
$atalhoWindows = $ambienteWindows.CreateShortcut($atalho)
$atalhoWindows.TargetPath = $executavelDestino
$atalhoWindows.WorkingDirectory = $Destino
$atalhoWindows.IconLocation = "$executavelDestino,0"
$atalhoWindows.Save()
Write-Output "Confira $configuracao antes de abrir o SEV. Banco e dependências permanecem inalterados."

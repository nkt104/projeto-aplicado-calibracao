$ErrorActionPreference = 'Stop'
$Project = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $Project
$Args = @('--noconfirm','--clean','--onedir','--windowed','--hidden-import','sqlite3','--name','Schulz_Calibracao',
  '--add-data','03_banco.sql;.','--add-data','04_classes.py;.','07_gerador_certificado.py')
if (Get-Command pyinstaller -ErrorAction SilentlyContinue) {
    pyinstaller @Args
} else {
    throw 'PyInstaller não está instalado. Instale openpyxl, reportlab e pyinstaller no Python escolhido e execute novamente.'
}
if ($LASTEXITCODE -ne 0) { throw 'O build do executável falhou.' }
Write-Host "Build concluído: $Project\dist\Schulz_Calibracao\Schulz_Calibracao.exe"

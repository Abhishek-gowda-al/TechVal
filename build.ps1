# Run from the repository root in PowerShell 7 with the virtual environment active.
$ErrorActionPreference='Stop'
$PSNativeCommandUseErrorActionPreference=$true
foreach ($folder in 'models','reports','presentations','charts') {
    New-Item -Force -ItemType Directory -Path $folder | Out-Null
}
python src/analysis.py
python src/model.py
& ./src/recalculate.ps1
python src/exhibits.py
python src/pitch.py
& ./src/export.ps1
python src/memo.py
python tests/verify.py

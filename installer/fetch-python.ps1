# Prepares artifacts\python: the Python runtime shipped with the installer for the add-in's sandbox
# (office_run_python). Uses the official Windows embeddable package plus pip-installed data libraries.
# Run once before build.ps1; build.ps1 / setup.iss include the folder when it exists.
#
#   powershell -ExecutionPolicy Bypass -File installer\fetch-python.ps1
#   powershell -ExecutionPolicy Bypass -File installer\fetch-python.ps1 -Version 3.13.5 -Packages "pandas numpy"

param(
    [string]$Version = '3.13.5',
    # Grouped by what the agent uses them for; PythonPackageCatalog (Core) describes each one to the agent.
    [string]$Packages = (@(
        'pandas numpy polars duckdb pyarrow python-calamine'          # tables, SQL on files, fast xlsx reading
        'scipy statsmodels scikit-learn'                              # statistics, regression, clustering
        'matplotlib seaborn'                                          # charts as images
        'pdfplumber pypdfium2 pypdf reportlab'                        # PDF: read text/tables, render, merge/split, create
        'openpyxl xlsxwriter xlrd python-docx docxtpl python-pptx'    # Office files on disk
        'pillow lxml beautifulsoup4 markdown jinja2 tabulate'         # images, XML/HTML, templating, text tables
        'rapidfuzz charset-normalizer unidecode num2words'            # fuzzy matching, encodings, Vietnamese text, numbers in words
        'qrcode python-barcode'                                       # codes
    ) -join ' ')
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
$target = Join-Path $repoRoot 'artifacts\python'
$work = Join-Path $env:TEMP ("officeai-python-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force -Path $work | Out-Null

try {
    $zip = Join-Path $work 'python-embed.zip'
    $url = "https://www.python.org/ftp/python/$Version/python-$Version-embed-amd64.zip"
    Write-Host "Downloading $url"
    Invoke-WebRequest -Uri $url -OutFile $zip -UseBasicParsing

    if (Test-Path $target) { Remove-Item -Recurse -Force $target }
    New-Item -ItemType Directory -Force -Path $target | Out-Null
    Expand-Archive -Path $zip -DestinationPath $target

    # The embeddable package ignores site-packages until "import site" is enabled in pythonXY._pth.
    $pth = Get-ChildItem $target -Filter 'python*._pth' | Select-Object -First 1
    $lines = Get-Content $pth.FullName | ForEach-Object { if ($_ -match '^\s*#\s*import site') { 'import site' } else { $_ } }
    if (-not ($lines -contains 'Lib\site-packages')) { $lines += 'Lib\site-packages' }
    Set-Content -Path $pth.FullName -Value $lines -Encoding ascii

    $getPip = Join-Path $work 'get-pip.py'
    Invoke-WebRequest -Uri 'https://bootstrap.pypa.io/get-pip.py' -OutFile $getPip -UseBasicParsing
    $python = Join-Path $target 'python.exe'
    & $python $getPip --no-warn-script-location
    if ($LASTEXITCODE -ne 0) { throw "get-pip failed ($LASTEXITCODE)" }

    & $python -m pip install --no-warn-script-location --only-binary=:all: $Packages.Split(' ', [StringSplitOptions]::RemoveEmptyEntries)
    if ($LASTEXITCODE -ne 0) { throw "pip install failed ($LASTEXITCODE)" }

    # The sandbox has no network by default, so pip is of no use at run time: drop it.
    & $python -m pip uninstall -y --quiet pip
    if ($LASTEXITCODE -ne 0) { throw "pip uninstall failed ($LASTEXITCODE)" }

    # officeai-packages.json: what is actually installed (import names + distributions). The add-in reads it to
    # tell the agent which libraries exist, so the agent never guesses an import that is not there.
    $manifestScript = Join-Path $work 'manifest.py'
    @'
import importlib.metadata as md, json, sys
dists = sorted({(d.metadata["Name"], d.version) for d in md.distributions()}, key=lambda x: x[0].lower())
imports = sorted(i for i in md.packages_distributions() if i.isidentifier() and not i.startswith("_"))
json.dump({"python": sys.version.split()[0],
           "distributions": [{"name": n, "version": v} for n, v in dists],
           "imports": imports}, open(sys.argv[1], "w", encoding="utf-8"), indent=1)
'@ | Set-Content -Path $manifestScript -Encoding utf8
    & $python $manifestScript (Join-Path $target 'officeai-packages.json')
    if ($LASTEXITCODE -ne 0) { throw "package manifest failed ($LASTEXITCODE)" }

    # Smaller installer: pip caches and bytecode are rebuilt on demand.
    Get-ChildItem $target -Recurse -Directory -Filter '__pycache__' | Remove-Item -Recurse -Force
    $size = (Get-ChildItem $target -Recurse -File | Measure-Object Length -Sum).Sum / 1MB
    Write-Host ("Python runtime ready in {0} ({1:N0} MB)" -f $target, $size)
}
finally {
    Remove-Item -Recurse -Force $work -ErrorAction SilentlyContinue
}

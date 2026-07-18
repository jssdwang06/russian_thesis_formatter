$ErrorActionPreference = "Stop"

$root = $PSScriptRoot
$python = Join-Path $root ".venv\Scripts\python.exe"
$frontend = Join-Path $root "frontend"

if (-not (Test-Path -LiteralPath $python)) {
    throw "Python virtual environment not found. Run: python -m venv .venv"
}

if (-not (Test-Path -LiteralPath (Join-Path $frontend "node_modules"))) {
    throw "Frontend dependencies not found. Run: npm.cmd install --prefix frontend"
}

$backend = Start-Process `
    -FilePath $python `
    -ArgumentList "app.py" `
    -WorkingDirectory $root `
    -WindowStyle Hidden `
    -PassThru

try {
    Set-Location -LiteralPath $frontend
    npm.cmd run dev
}
finally {
    Set-Location -LiteralPath $root
    if (-not $backend.HasExited) {
        Stop-Process -Id $backend.Id
    }
}

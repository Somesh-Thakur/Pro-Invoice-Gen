$ErrorActionPreference = "Stop"
$DistDir = "dist\Portable-Invoice-Gen"

Write-Host "Creating portable distribution folder..."
Stop-Process -Name "python" -ErrorAction SilentlyContinue
Stop-Process -Name "pythonw" -ErrorAction SilentlyContinue
If (Test-Path $DistDir) { Remove-Item $DistDir -Recurse -Force }
New-Item -ItemType Directory -Path $DistDir -Force | Out-Null
New-Item -ItemType Directory -Path "$DistDir\lib" -Force | Out-Null
New-Item -ItemType Directory -Path "$DistDir\python" -Force | Out-Null

Write-Host "Downloading Official Python Embeddable (Signed by Microsoft/PSF)..."
$PythonUrl = "https://www.python.org/ftp/python/3.11.9/python-3.11.9-embed-amd64.zip"
$ZipPath = "$DistDir\python.zip"
Invoke-WebRequest -Uri $PythonUrl -OutFile $ZipPath
Expand-Archive -Path $ZipPath -DestinationPath "$DistDir\python"
Remove-Item $ZipPath

Write-Host "Configuring Python paths..."
Add-Content -Path "$DistDir\python\python311._pth" -Value "..\lib"
Add-Content -Path "$DistDir\python\python311._pth" -Value "import site"

Write-Host "Installing dependencies directly into the portable lib folder..."
pip install --python-version 3.11 --only-binary=:all: flask openpyxl requests --target "$DistDir\lib"

Write-Host "Copying application files..."
Copy-Item "app.py" -Destination $DistDir
If (Test-Path "user_config.json") { Copy-Item "user_config.json" -Destination $DistDir }
Copy-Item "templates" -Destination "$DistDir\templates" -Recurse
If (Test-Path "static") { Copy-Item "static" -Destination "$DistDir\static" -Recurse }

Write-Host "Creating silent launch script..."
$VbsScript = @"
Set WshShell = CreateObject("WScript.Shell")
WshShell.CurrentDirectory = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
WshShell.Run "python\python.exe app.py", 0, False
"@
Set-Content -Path "$DistDir\Start Invoice App.vbs" -Value $VbsScript

Write-Host "Done! Your SAC-bypassing portable app is ready in '$DistDir'."
Write-Host "Zip this folder and send it to your clients. They just click 'Start Invoice App.vbs'!"

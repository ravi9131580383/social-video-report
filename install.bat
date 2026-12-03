@echo off
setlocal
title Social Video Report - Install
set "APP=%USERPROFILE%\SocialVideoReport"
set "ZIPURL=https://github.com/ravi9131580383/social-video-report/archive/refs/heads/main.zip"
set "PATH=%LOCALAPPDATA%\Programs\Python\Python312;%LOCALAPPDATA%\Programs\Python\Python312\Scripts;%LOCALAPPDATA%\Microsoft\WinGet\Links;%PATH%"

echo ==========================================================
echo    Social Video Report - EK CLICK INSTALL
echo    Sab kuch apne-aap hoga, bas window khuli rehne dein.
echo    (Ye file dobara chalane par tool UPDATE bhi ho jata hai)
echo ==========================================================
echo.

echo [1/6] Tool download ho raha hai...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; $t=Join-Path $env:TEMP 'svr_install'; Remove-Item $t -Recurse -Force -ErrorAction SilentlyContinue; New-Item -ItemType Directory $t | Out-Null; Invoke-WebRequest -UseBasicParsing '%ZIPURL%' -OutFile (Join-Path $t 'a.zip'); Expand-Archive (Join-Path $t 'a.zip') $t -Force; New-Item -ItemType Directory -Force '%APP%' | Out-Null; Copy-Item (Join-Path $t 'social-video-report-main\*') '%APP%' -Recurse -Force"
if errorlevel 1 goto fail_download
echo       Tool yahan rakha gaya: %APP%

python --version >nul 2>nul
if not errorlevel 1 goto have_python
echo [2/6] Python install ho raha hai...
winget install -e --id Python.Python.3.12 --scope user --accept-source-agreements --accept-package-agreements
python --version >nul 2>nul
if errorlevel 1 goto fail_python
:have_python
echo [2/6] Python taiyaar.

echo [3/6] FFmpeg install ho raha hai...
winget install -e --id Gyan.FFmpeg --accept-source-agreements --accept-package-agreements >nul 2>nul
echo [4/6] Deno install ho raha hai (YouTube ke liye)...
winget install -e --id DenoLand.Deno --accept-source-agreements --accept-package-agreements >nul 2>nul

echo [5/6] Python packages install ho rahe hain (kuch minute)...
python -m pip install --upgrade pip -q
python -m pip install -r "%APP%\requirements.txt"
if errorlevel 1 goto fail_pip

if exist "%LOCALAPPDATA%\Programs\Ollama\ollama.exe" goto shortcut
echo.
echo ----------------------------------------------------------
echo  Offline AI (Ollama, lagbhag 3 GB) bhi install karein?
echo  Online (Groq) limit khatam hone par ye backup ka kaam karta hai.
echo ----------------------------------------------------------
set "OFFLINE=y"
set /p OFFLINE=Install karein? (y/n) [y]: 
if /i not "%OFFLINE%"=="y" goto shortcut
winget install -e --id Ollama.Ollama --accept-source-agreements --accept-package-agreements
set "OLLAMA_EXE=%LOCALAPPDATA%\Programs\Ollama\ollama.exe"
if not exist "%OLLAMA_EXE%" goto shortcut
start "" /min "%OLLAMA_EXE%" serve
timeout /t 5 >nul
"%OLLAMA_EXE%" pull gemma3:4b

:shortcut
echo [6/6] Desktop par shortcut ban raha hai...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Social Video Report.lnk'); $s.TargetPath='%APP%\run.bat'; $s.WorkingDirectory='%APP%'; $s.IconLocation=$env:SystemRoot+'\System32\imageres.dll,18'; $s.Save()"

echo.
echo ==========================================================
echo  INSTALL POORA HUA!
echo  Aage se Desktop par "Social Video Report" icon par double-click karein.
echo  Abhi tool shuru ho raha hai...
echo ==========================================================
echo.
cd /d "%APP%"
call run.bat
exit /b

:fail_download
echo.
echo  ! Tool download nahi hua. Internet check karke ye file dobara chalayein.
pause
exit /b 1
:fail_python
echo.
echo  ! Python install ho gaya par abhi mil nahi raha.
echo    Ye window band karke install.bat DOBARA chalayein.
pause
exit /b 1
:fail_pip
echo.
echo  ! Packages install nahi hue. Internet check karke install.bat dobara chalayein.
pause
exit /b 1

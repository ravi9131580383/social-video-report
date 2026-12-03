@echo off
cd /d "%~dp0"
echo ==========================================================
echo    Social Video Report - SETUP  (sirf pehli baar chalana hai)
echo ==========================================================
echo.

python --version >nul 2>nul
if errorlevel 1 goto install_python
echo [1/4] Python mil gaya.

echo [2/4] FFmpeg install ho raha hai (video/audio ke liye)...
winget install -e --id Gyan.FFmpeg --accept-source-agreements --accept-package-agreements

echo [3/4] Deno install ho raha hai (YouTube download ke liye zaroori)...
winget install -e --id DenoLand.Deno --accept-source-agreements --accept-package-agreements

echo [4/4] Python packages install ho rahe hain...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

echo.
echo ----------------------------------------------------------
echo  Offline AI (Ollama, lagbhag 3 GB) bhi install karna hai?
echo  - Agar aap Groq / Claude key (online) use karenge to zaroori nahi.
echo  - Ye backup ki tarah kaam aata hai jab online limit khatam ho.
echo ----------------------------------------------------------
set /p OFFLINE=Install karein? (y/n): 
if /i not "%OFFLINE%"=="y" goto done

winget install -e --id Ollama.Ollama --accept-source-agreements --accept-package-agreements
set "OLLAMA_EXE=%LOCALAPPDATA%\Programs\Ollama\ollama.exe"
where ollama >nul 2>nul && set "OLLAMA_EXE=ollama"
start "" /min "%OLLAMA_EXE%" serve
timeout /t 5 >nul
"%OLLAMA_EXE%" pull gemma3:4b
goto done

:install_python
echo [1/4] Python install ho raha hai...
winget install -e --id Python.Python.3.12 --accept-source-agreements --accept-package-agreements
echo.
echo Python install ho gaya. Ye window BAND karein aur setup.bat DOBARA chalayein.
pause
exit /b

:done
echo.
echo ==========================================================
echo  SETUP POORA HUA.  Ye window band karein, phir run.bat chalayein.
echo ==========================================================
pause

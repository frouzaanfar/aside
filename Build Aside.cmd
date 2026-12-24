@echo off
rem Builds Aside.exe from Aside.cs with the C# compiler that is part of Windows, then starts it.
rem It downloads nothing and needs no administrator rights.
setlocal
cd /d "%~dp0"
set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" set "CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
if not exist "%CSC%" goto nocompiler
if not exist "Aside.cs" goto nosource
set "OUT=%LOCALAPPDATA%\Aside"
if not exist "%OUT%" mkdir "%OUT%"
taskkill /f /im Aside.exe >nul 2>&1
ping -n 2 127.0.0.1 >nul
"%CSC%" /nologo /target:winexe /optimize /r:System.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /out:"%OUT%\Aside.exe" Aside.cs
if errorlevel 1 goto failed
powershell -NoProfile -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Programs')+'\Aside.lnk');$s.TargetPath=$env:LOCALAPPDATA+'\Aside\Aside.exe';$s.Save()" >nul 2>&1
echo.
echo Aside is ready. It is starting now, and it is in the Start menu as "Aside".
start "" "%OUT%\Aside.exe"
timeout /t 4 >nul
exit /b 0

:nocompiler
echo The Windows C# compiler was not found. Nothing was changed.
pause
exit /b 1
:nosource
echo Aside.cs is not here. Extract the whole zip first, then run this again.
pause
exit /b 1
:failed
echo The build did not work. The lines above say why.
pause
exit /b 1

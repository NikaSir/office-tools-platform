@echo off
setlocal
cd /d "%~dp0"
if /I not "%VSCMD_ARG_TGT_ARCH%"=="x64" (
  echo Run from the Visual Studio x64 Native Tools Command Prompt.
  exit /b 1
)
if not exist build mkdir build
set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" exit /b 1
"%CSC%" /nologo /target:winexe /platform:anycpu /optimize+ /out:build\OfficeSendToOutlook.exe /reference:System.Windows.Forms.dll /reference:Microsoft.CSharp.dll Worker.cs
if errorlevel 1 exit /b 1
cl /nologo /std:c++17 /EHsc /utf-8 /O2 /W4 /MT /LD /Fo:build\ExplorerCommand.obj ExplorerCommand.cpp /link /OUT:build\OfficeExplorerOutlook.dll /EXPORT:DllGetClassObject /EXPORT:DllCanUnloadNow ole32.lib shlwapi.lib user32.lib uuid.lib
if errorlevel 1 exit /b 1
echo Build complete. Package signing and deployment are separate gates.

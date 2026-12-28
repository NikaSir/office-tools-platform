@echo off
setlocal
cd /d "%~dp0"
call Build.cmd
if errorlevel 1 exit /b 1
set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
"%CSC%" /nologo /target:exe /main:WorkerTests /out:build\WorkerTests.exe /reference:System.Windows.Forms.dll /reference:Microsoft.CSharp.dll Worker.cs WorkerTests.cs
if errorlevel 1 exit /b 1
build\WorkerTests.exe
if errorlevel 1 exit /b 1
cl /nologo /std:c++17 /EHsc /utf-8 /MT /Fo:build\ExplorerCommandTests.obj ExplorerCommandTests.cpp /link /OUT:build\ExplorerCommandTests.exe ole32.lib uuid.lib
if errorlevel 1 exit /b 1
pushd build
ExplorerCommandTests.exe
set "TEST_RESULT=%ERRORLEVEL%"
popd
exit /b %TEST_RESULT%

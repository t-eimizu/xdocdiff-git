@echo off
rem xdocdiff-git build script (Visual Studio 2022 / Build Tools 2022)
rem Usage: build.bat [Release|Debug] [x64|x86]
setlocal

set CONFIG=%~1
if "%CONFIG%"=="" set CONFIG=Release
set PLATFORM=%~2
if "%PLATFORM%"=="" set PLATFORM=x64

set VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe
if not exist "%VSWHERE%" (
    echo vswhere.exe not found. Install Visual Studio 2022 or Build Tools 2022 with "Desktop development with C++".
    exit /b 1
)

set MSBUILD=
for /f "usebackq tokens=*" %%i in (`"%VSWHERE%" -latest -products * -requires Microsoft.Component.MSBuild -find MSBuild\**\Bin\MSBuild.exe`) do set MSBUILD=%%i
if "%MSBUILD%"=="" (
    echo MSBuild.exe not found.
    exit /b 1
)

"%MSBUILD%" "%~dp0xdocdiff-git.sln" /m /nologo /v:minimal /p:Configuration=%CONFIG% /p:Platform=%PLATFORM%
exit /b %ERRORLEVEL%

@echo off
rem Build cdlltest.dll as 32 bit (VB6 is x86 only), static CRT so there is no runtime dependency.
rem Set VCVARS to your vcvarsall.bat, or let vswhere find it.
setlocal
if "%VCVARS%"=="" for /f "usebackq delims=" %%i in (`"%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe" -latest -products * -property installationPath`) do set "VCVARS=%%i\VC\Auxiliary\Build\vcvarsall.bat"
if not exist "%VCVARS%" (echo vcvarsall.bat not found, set VCVARS & exit /b 1)
call "%VCVARS%" x86 >nul || exit /b 1
cd /d "%~dp0"
cl /nologo /W3 /O2 /MT /LD cdlltest.c /link /DEF:cdlltest.def oleaut32.lib /OUT:cdlltest.dll || exit /b 1
dumpbin /nologo /exports cdlltest.dll | findstr /r /c:"^ *[0-9][0-9]* *[0-9A-F][0-9A-F]* [0-9A-F]"

@echo off
setlocal
set VERSION=4.0

set CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
set VERFILE=%TEMP%\MuteLock-Version.cs
set MANIFEST=%TEMP%\MuteLock.manifest
cd /d "%~dp0"

>"%VERFILE%" echo [assembly: System.Reflection.AssemblyVersion("%VERSION%")]
>>"%VERFILE%" echo [assembly: System.Reflection.AssemblyFileVersion("%VERSION%")]

>"%MANIFEST%" echo ^<assembly manifestVersion='1.0' xmlns='urn:schemas-microsoft-com:asm.v1'^>
>>"%MANIFEST%" echo ^<trustInfo xmlns='urn:schemas-microsoft-com:asm.v3'^>^<security^>^<requestedPrivileges^>
>>"%MANIFEST%" echo ^<requestedExecutionLevel level='requireAdministrator' uiAccess='false'/^>
>>"%MANIFEST%" echo ^</requestedPrivileges^>^</security^>^</trustInfo^>
>>"%MANIFEST%" echo ^</assembly^>

"%CSC%" /nologo /target:winexe /platform:x64 /optimize+ /out:MuteLock.exe /win32icon:MuteLock.ico /win32manifest:"%MANIFEST%" /r:System.ServiceProcess.dll MuteLock.cs "%VERFILE%"
set RESULT=%ERRORLEVEL%

del "%VERFILE%" "%MANIFEST%"

echo.
if %RESULT%==0 (echo Built MuteLock.exe v%VERSION%) else (echo Build failed)
pause
exit /b %RESULT%

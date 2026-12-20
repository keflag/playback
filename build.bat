@echo off
rem Build with MSVC directly (no CMake needed). Output: build\playback.exe
rem src\app.manifest asks for requireAdministrator, so the overlay runs at the same
rem integrity level as an elevated PowerPoint and GetActiveObject (ROT) can attach.
rem Expect a UAC prompt on every launch.
setlocal
call "C:\Program Files\Microsoft Visual Studio\18\Enterprise\VC\Auxiliary\Build\vcvars64.bat" >nul
if errorlevel 1 (
    echo vcvars64.bat not found, edit the path in this file
    exit /b 1
)
if not exist build mkdir build
cl /nologo /std:c++20 /EHsc /O2 /MT /utf-8 /W3 /wd4267 /wd4244 /DUNICODE /D_UNICODE /Fo:build\ /Fe:build\playback.exe src\main.cpp src\probe.cpp src\ink.cpp src\freehand.cpp src\store.cpp src\session.cpp src\capture.cpp src\player.cpp src\tray.cpp src\slidepick.cpp /link /SUBSYSTEM:WINDOWS /MANIFEST:EMBED /MANIFESTUAC:NO /MANIFESTINPUT:src\app.manifest
if errorlevel 1 exit /b 1
rem 工具条 PNG 图标随 exe 一起放到 build\icons（运行时按 exe 目录探测）
if exist icons xcopy /E /I /Y icons build\icons\ >nul
echo BUILD OK: build\playback.exe
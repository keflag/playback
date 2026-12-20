cmake_minimum_required(VERSION 3.20)
project(playback LANGUAGES CXX)

set(CMAKE_CXX_STANDARD 20)
set(CMAKE_CXX_STANDARD_REQUIRED ON)

add_executable(playback WIN32
    src/main.cpp
    src/probe.cpp
    src/ink.cpp
    src/freehand.cpp
    src/store.cpp
    src/session.cpp
    src/capture.cpp
    src/player.cpp
    src/tray.cpp
    src/slidepick.cpp
    src/app.manifest
)

# /utf-8 必须带：源码里有中文字符串字面量
target_compile_options(playback PRIVATE /utf-8 /W3 /EHsc /O2)

# 默认以管理员运行（src/app.manifest）：与提权的 PowerPoint 同完整性，ROT 才挂得上。
# MANIFESTUAC:NO 关掉自动生成的那份 asInvoker 片段，否则会和清单里的 requireAdministrator 冲突
target_link_options(playback PRIVATE /MANIFEST:EMBED /MANIFESTUAC:NO)

target_link_libraries(playback PRIVATE
    d3d11 dxgi dcomp d2d1 dwrite
    oleacc ole32 oleaut32 user32 gdi32 shell32
    windowscodecs comctl32
)

# 工具条 PNG 图标复制到可执行文件旁的 icons\，运行时按 exe 目录加载
add_custom_command(TARGET playback POST_BUILD
    COMMAND ${CMAKE_COMMAND} -E copy_directory
            "${CMAKE_CURRENT_SOURCE_DIR}/icons"
            "$<TARGET_FILE_DIR:playback>/icons"
    COMMENT "Copying icons/ next to playback.exe")
